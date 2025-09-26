VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS203 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExport 
      Caption         =   "ตัวอย่างไฟล์"
      Height          =   375
      Left            =   8280
      TabIndex        =   125
      Top             =   6960
      Width           =   1185
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "นำเข้าไฟล์"
      Height          =   375
      Left            =   6900
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9000
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7620
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   17
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   60
         TabIndex        =   21
         Top             =   6300
         Width           =   11355
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   60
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   60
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
            Left            =   6420
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   60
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
            Left            =   9480
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   60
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
         Begin VB.Label Label38 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5460
            TabIndex        =   29
            Top             =   105
            Width           =   855
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8400
            TabIndex        =   28
            Top             =   105
            Width           =   975
         End
         Begin VB.Label Label48 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2580
            TabIndex        =   27
            Top             =   105
            Width           =   855
         End
         Begin VB.Label Label49 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   -240
            TabIndex        =   26
            Top             =   105
            Width           =   855
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   3780
         Left            =   150
         TabIndex        =   40
         Top             =   2520
         Width           =   11430
         Begin VB.Frame tab3 
            BackColor       =   &H00E8EFE0&
            Height          =   2670
            Left            =   210
            TabIndex        =   76
            Top             =   0
            Visible         =   0   'False
            Width           =   5310
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   6
               Left            =   8685
               Style           =   1  'Graphical
               TabIndex        =   118
               TabStop         =   0   'False
               Top             =   945
               Width           =   375
            End
            Begin EMS.ComboSelect cboStoreName 
               Height          =   315
               Left            =   1515
               TabIndex        =   102
               Top             =   240
               Width           =   2505
               _ExtentX        =   4419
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
               RoleName        =   "เจ้าหน้าที่พัสดุ"
            End
            Begin VB.CommandButton cmdDate 
               Enabled         =   0   'False
               Height          =   315
               Index           =   7
               Left            =   2805
               Style           =   1  'Graphical
               TabIndex        =   79
               TabStop         =   0   'False
               Top             =   945
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Enabled         =   0   'False
               Height          =   315
               Index           =   8
               Left            =   2805
               Style           =   1  'Graphical
               TabIndex        =   78
               TabStop         =   0   'False
               Top             =   2070
               Width           =   375
            End
            Begin VB.CommandButton cmdRecieve 
               Caption         =   "ตรวจรับ"
               Height          =   375
               Left            =   8745
               TabIndex        =   77
               Top             =   3120
               Width           =   1840
            End
            Begin EMS.SmartTextBox txtStorePos 
               Height          =   315
               Left            =   1515
               TabIndex        =   80
               Top             =   585
               Width           =   2415
               _ExtentX        =   4260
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
            Begin MSMask.MaskEdBox MskDate 
               Height          =   315
               Index           =   7
               Left            =   1515
               TabIndex        =   81
               Top             =   945
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtHeadStorePos 
               Height          =   315
               Left            =   1515
               TabIndex        =   82
               Top             =   1710
               Width           =   2415
               _ExtentX        =   4260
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
            Begin MSMask.MaskEdBox MskDate 
               Height          =   315
               Index           =   8
               Left            =   1530
               TabIndex        =   83
               Top             =   2070
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboHeadStoreName 
               Height          =   315
               Left            =   1515
               TabIndex        =   103
               Top             =   1350
               Width           =   2505
               _ExtentX        =   4419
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
               RoleName        =   "หัวหน้าพัสดุ"
            End
            Begin EMS.SmartTextBox txtHeadOffPos 
               Height          =   315
               Left            =   7395
               TabIndex        =   119
               Top             =   585
               Width           =   2415
               _ExtentX        =   4260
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
            Begin MSMask.MaskEdBox MskDate 
               Height          =   315
               Index           =   6
               Left            =   7395
               TabIndex        =   120
               Top             =   945
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboHeadOffName 
               Height          =   315
               Left            =   7395
               TabIndex        =   121
               Top             =   240
               Width           =   2505
               _ExtentX        =   4419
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
               RoleName        =   "หัวหน้าหน่วยงาน"
            End
            Begin VB.Label Label58 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   6930
               TabIndex        =   124
               Top             =   945
               Width           =   360
            End
            Begin VB.Label Label56 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   6690
               TabIndex        =   123
               Top             =   585
               Width           =   600
            End
            Begin VB.Label lblHeadOffRole 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "หัวหน้าหน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   4710
               TabIndex        =   122
               Top             =   240
               Width           =   2580
            End
            Begin VB.Label Label29 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   1125
               TabIndex        =   89
               Top             =   945
               Width           =   360
            End
            Begin VB.Label Label20 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   885
               TabIndex        =   88
               Top             =   585
               Width           =   600
            End
            Begin VB.Label lblStoreRole 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เจ้าหน้าที่พัสดุ"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   45
               TabIndex        =   87
               Top             =   240
               Width           =   1440
            End
            Begin VB.Label Label47 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   1125
               TabIndex        =   86
               Top             =   2070
               Width           =   360
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   885
               TabIndex        =   85
               Top             =   1710
               Width           =   600
            End
            Begin VB.Label lblHeadStoreRole 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "หัวหน้าพัสดุ"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   45
               TabIndex        =   84
               Top             =   1365
               Width           =   1440
            End
         End
         Begin VB.Frame tab2 
            BackColor       =   &H00E8EFE0&
            Height          =   3690
            Left            =   -3660
            TabIndex        =   50
            Top             =   240
            Visible         =   0   'False
            Width           =   14730
            Begin VB.CommandButton cmdDate 
               Enabled         =   0   'False
               Height          =   315
               Index           =   2
               Left            =   2805
               Style           =   1  'Graphical
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   945
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Enabled         =   0   'False
               Height          =   315
               Index           =   3
               Left            =   2805
               Style           =   1  'Graphical
               TabIndex        =   54
               TabStop         =   0   'False
               Top             =   2070
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   4
               Left            =   2805
               Style           =   1  'Graphical
               TabIndex        =   53
               TabStop         =   0   'False
               Top             =   3240
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   5
               Left            =   8685
               Style           =   1  'Graphical
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   945
               Width           =   375
            End
            Begin VB.CommandButton cmdApprSend 
               Caption         =   "อนุมัติส่งเครื่องจักรกล"
               Height          =   375
               Left            =   8745
               TabIndex        =   51
               Top             =   3120
               Width           =   2445
            End
            Begin MSMask.MaskEdBox MskDate 
               Height          =   315
               Index           =   2
               Left            =   1530
               TabIndex        =   56
               Top             =   945
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtAuditPos 
               Height          =   315
               Left            =   1515
               TabIndex        =   57
               Top             =   585
               Width           =   2415
               _ExtentX        =   4260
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
            Begin EMS.SmartTextBox txtAccPos 
               Height          =   315
               Left            =   1515
               TabIndex        =   58
               Top             =   1710
               Width           =   2415
               _ExtentX        =   4260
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
            Begin MSMask.MaskEdBox MskDate 
               Height          =   315
               Index           =   3
               Left            =   1515
               TabIndex        =   59
               Top             =   2070
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtSenderPos 
               Height          =   315
               Left            =   1515
               TabIndex        =   60
               Top             =   2880
               Width           =   2415
               _ExtentX        =   4260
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
            Begin MSMask.MaskEdBox MskDate 
               Height          =   315
               Index           =   4
               Left            =   1515
               TabIndex        =   61
               Top             =   3240
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtApprPos 
               Height          =   315
               Left            =   7395
               TabIndex        =   62
               Top             =   585
               Width           =   2415
               _ExtentX        =   4260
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
            Begin MSMask.MaskEdBox MskDate 
               Height          =   315
               Index           =   5
               Left            =   7395
               TabIndex        =   63
               Top             =   945
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboAuditName 
               Height          =   315
               Left            =   1530
               TabIndex        =   104
               Top             =   240
               Width           =   2505
               _ExtentX        =   4419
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
               RoleName        =   "ผู้ตรวจทาน"
            End
            Begin EMS.ComboSelect cboAccName 
               Height          =   315
               Left            =   1515
               TabIndex        =   105
               Top             =   1365
               Width           =   2505
               _ExtentX        =   4419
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
               RoleName        =   "ผู้ลงบัญชีจ่าย"
            End
            Begin EMS.ComboSelect cboSenderName 
               Height          =   315
               Left            =   1515
               TabIndex        =   106
               Top             =   2520
               Width           =   2505
               _ExtentX        =   4419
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
               RoleName        =   "ผู้ส่งมอบ"
            End
            Begin EMS.ComboSelect cboApprName 
               Height          =   315
               Left            =   7395
               TabIndex        =   107
               Top             =   240
               Width           =   2505
               _ExtentX        =   4419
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
               RoleName        =   "ผู้อนุมัติ"
            End
            Begin VB.Label lblAuditRole 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ตรวจทาน"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   645
               TabIndex        =   75
               Top             =   240
               Width           =   840
            End
            Begin VB.Label Label60 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   885
               TabIndex        =   74
               Top             =   585
               Width           =   600
            End
            Begin VB.Label Label62 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   1125
               TabIndex        =   73
               Top             =   945
               Width           =   360
            End
            Begin VB.Label Label34 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   1125
               TabIndex        =   72
               Top             =   2070
               Width           =   360
            End
            Begin VB.Label Label37 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   885
               TabIndex        =   71
               Top             =   1710
               Width           =   600
            End
            Begin VB.Label lblAccRole 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ลงบัญชีจ่าย"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   45
               TabIndex        =   70
               Top             =   1365
               Width           =   1440
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   1125
               TabIndex        =   69
               Top             =   3240
               Width           =   360
            End
            Begin VB.Label Label41 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Index           =   1
               Left            =   885
               TabIndex        =   68
               Top             =   2880
               Width           =   600
            End
            Begin VB.Label lblSenderRole 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ส่งมอบ"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   45
               TabIndex        =   67
               Top             =   2535
               Width           =   1440
            End
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   6930
               TabIndex        =   66
               Top             =   945
               Width           =   360
            End
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   6690
               TabIndex        =   65
               Top             =   585
               Width           =   600
            End
            Begin VB.Label lblApprRole 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้อนุมัติ"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   4800
               TabIndex        =   64
               Top             =   240
               Width           =   2490
            End
         End
         Begin VB.Frame tab1 
            BackColor       =   &H00E8EFE0&
            Height          =   3585
            Left            =   -2460
            TabIndex        =   41
            Top             =   300
            Width           =   10635
            Begin VB.CommandButton cmdAddDetail 
               Caption         =   "เพิ่มรายการ"
               Height          =   350
               Left            =   9840
               TabIndex        =   109
               Top             =   2400
               Width           =   1215
            End
            Begin VB.CommandButton cmdDoh_id 
               Caption         =   "..."
               Height          =   300
               Left            =   4530
               Style           =   1  'Graphical
               TabIndex        =   42
               TabStop         =   0   'False
               Top             =   2385
               Width           =   315
            End
            Begin EMS.SmartTextBox txtRemark_Receive 
               Height          =   315
               Left            =   2595
               TabIndex        =   43
               TabStop         =   0   'False
               Top             =   3285
               Width           =   7200
               _ExtentX        =   12700
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtRemark 
               Height          =   315
               Left            =   2595
               TabIndex        =   44
               TabStop         =   0   'False
               Top             =   2835
               Width           =   7200
               _ExtentX        =   12700
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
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
            Begin MSMask.MaskEdBox mskDoh_no 
               Height          =   300
               Left            =   2595
               TabIndex        =   45
               Top             =   2385
               Width           =   1875
               _ExtentX        =   3307
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   12
               Mask            =   "##-####-##-#"
               PromptChar      =   "_"
            End
            Begin GridEX20.GridEX grdData 
               Height          =   2205
               Left            =   180
               TabIndex        =   46
               Top             =   135
               Width           =   10935
               _ExtentX        =   19288
               _ExtentY        =   3889
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               PreviewRowLines =   3
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               RowHeaders      =   -1  'True
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS203.frx":0000
               FormatStyle(2)  =   "frmEMSS203.frx":015C
               FormatStyle(3)  =   "frmEMSS203.frx":020C
               FormatStyle(4)  =   "frmEMSS203.frx":02C0
               FormatStyle(5)  =   "frmEMSS203.frx":0398
               FormatStyle(6)  =   "frmEMSS203.frx":0450
               FormatStyle(7)  =   "frmEMSS203.frx":0530
               ImageCount      =   0
               PrinterProperties=   "frmEMSS203.frx":0550
            End
            Begin EMS.SmartTextBox txtRentGroupName 
               Height          =   315
               Left            =   4920
               TabIndex        =   116
               TabStop         =   0   'False
               Top             =   2370
               Width           =   4845
               _ExtentX        =   8546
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
            Begin VB.CommandButton cmdDelDetail 
               Caption         =   "ลบรายการ"
               Height          =   350
               Left            =   9840
               TabIndex        =   110
               Top             =   3120
               Width           =   1215
            End
            Begin VB.CommandButton cmdDetailSave 
               Caption         =   "บันทึกรายการ"
               Height          =   350
               Left            =   9840
               TabIndex        =   108
               Top             =   2760
               Width           =   1215
            End
            Begin VB.CommandButton cmdDetailCancel 
               Caption         =   "ยกเลิกรายการ"
               Height          =   350
               Left            =   9840
               TabIndex        =   112
               Top             =   3120
               Width           =   1215
            End
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   350
               Left            =   9840
               TabIndex        =   111
               Top             =   2760
               Width           =   1215
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเหตุของผู้รับ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   135
               TabIndex        =   49
               Top             =   3285
               Width           =   2370
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเหตุของผู้โอน เช่น เหตุผลการย้าย, อุปกรณ์ติดรถ ฯลฯ"
               ForeColor       =   &H00000000&
               Height          =   615
               Left            =   135
               TabIndex        =   48
               Top             =   2775
               Width           =   2370
            End
            Begin VB.Label Label41 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเลขเครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   0
               Left            =   870
               TabIndex        =   47
               Top             =   2385
               Width           =   1635
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายละเอียดเครื่องจักร"
            Height          =   495
            Left            =   150
            TabIndex        =   90
            Top             =   3210
            Visible         =   0   'False
            Width           =   705
            Begin EMS.SmartTextBox txtEng_id 
               Height          =   315
               Left            =   1800
               TabIndex        =   91
               TabStop         =   0   'False
               Top             =   420
               Width           =   720
               _ExtentX        =   1270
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
            Begin EMS.SmartTextBox txtEng_name 
               Height          =   315
               Left            =   2565
               TabIndex        =   92
               TabStop         =   0   'False
               Top             =   420
               Width           =   7050
               _ExtentX        =   12435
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
            Begin EMS.SmartTextBox txtMake_id 
               Height          =   315
               Left            =   1800
               TabIndex        =   93
               TabStop         =   0   'False
               Top             =   780
               Width           =   720
               _ExtentX        =   1270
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
            Begin EMS.SmartTextBox txtMake_name 
               Height          =   315
               Left            =   2565
               TabIndex        =   94
               TabStop         =   0   'False
               Top             =   780
               Width           =   7050
               _ExtentX        =   12435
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
               Left            =   1800
               TabIndex        =   95
               TabStop         =   0   'False
               Top             =   1500
               Width           =   2175
               _ExtentX        =   3836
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
            Begin EMS.SmartTextBox txtCap_id 
               Height          =   315
               Left            =   1800
               TabIndex        =   96
               TabStop         =   0   'False
               Top             =   1140
               Width           =   720
               _ExtentX        =   1270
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
            Begin EMS.SmartTextBox txtCap_name 
               Height          =   315
               Left            =   2565
               TabIndex        =   97
               TabStop         =   0   'False
               Top             =   1140
               Width           =   7050
               _ExtentX        =   12435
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
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "รหัสเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   510
               TabIndex        =   101
               Top             =   420
               Width           =   1200
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ยี่ห้อเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   495
               TabIndex        =   100
               Top             =   780
               Width           =   1215
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ทะเบียนเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   210
               TabIndex        =   99
               Top             =   1500
               Width           =   1500
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "สมรรถนะเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   98
               Top             =   1140
               Width           =   1590
            End
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "โอนย้ายศูนย์เครื่องจักรกล"
         Height          =   1110
         Left            =   150
         TabIndex        =   30
         Top             =   945
         Width           =   11400
         Begin VB.CommandButton cmdOrg_id 
            Caption         =   "..."
            Height          =   300
            Left            =   2540
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   690
            Width           =   315
         End
         Begin EMS.SmartTextBox txtNew_Org_name 
            Height          =   315
            Left            =   2925
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   690
            Width           =   8325
            _ExtentX        =   14684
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
         Begin EMS.SmartTextBox txtOld_Org_id 
            Height          =   315
            Left            =   1740
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   330
            Width           =   765
            _ExtentX        =   1349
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
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   330
            Width           =   8325
            _ExtentX        =   14684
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
         Begin MSMask.MaskEdBox mskNew_Org_code 
            Height          =   300
            Left            =   1740
            TabIndex        =   3
            Top             =   690
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   255
            TabIndex        =   35
            Top             =   690
            Width           =   1440
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จากศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   165
            TabIndex        =   34
            Top             =   330
            Width           =   1530
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เงื่อนไข"
         Height          =   780
         Left            =   150
         TabIndex        =   18
         Top             =   255
         Width           =   11400
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   9
            Left            =   8355
            Style           =   1  'Graphical
            TabIndex        =   114
            TabStop         =   0   'False
            Top             =   360
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8355
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   15
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5535
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   15
            Width           =   315
         End
         Begin VB.CommandButton cmdDoc_no 
            Caption         =   "..."
            Height          =   300
            Left            =   3150
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   15
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDoc_no 
            Height          =   315
            Left            =   1260
            TabIndex        =   0
            Top             =   15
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   300
            Index           =   0
            Left            =   4245
            TabIndex        =   1
            Top             =   15
            Width           =   1260
            _ExtentX        =   2223
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   300
            Index           =   1
            Left            =   7065
            TabIndex        =   2
            Top             =   15
            Width           =   1260
            _ExtentX        =   2223
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtUpdate_Rec_Date 
            Height          =   315
            Left            =   10290
            TabIndex        =   113
            TabStop         =   0   'False
            Top             =   360
            Width           =   960
            _ExtentX        =   1693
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   300
            Index           =   9
            Left            =   7065
            TabIndex        =   115
            Top             =   360
            Width           =   1260
            _ExtentX        =   2223
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   8850
            TabIndex        =   117
            Top             =   30
            Width           =   2415
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่รับโอน"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   6
            Left            =   5505
            TabIndex        =   38
            Top             =   360
            Width           =   1515
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่โอนย้าย"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   5
            Left            =   6120
            TabIndex        =   37
            Top             =   30
            Width           =   900
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่รับโอน (ระบบ)"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   4
            Left            =   8850
            TabIndex        =   36
            Top             =   405
            Width           =   1350
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   3645
            TabIndex        =   20
            Top             =   45
            Width           =   555
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบโอนย้าย"
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   0
            Left            =   30
            TabIndex        =   19
            Top             =   60
            Width           =   1155
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   345
         Left            =   150
         TabIndex        =   39
         Top             =   2160
         Width           =   10605
         _ExtentX        =   18706
         _ExtentY        =   609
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5520
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog exportToPdf 
      Left            =   12000
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog importFromCsv 
      Left            =   9600
      Top             =   6990
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS203"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mReport As Object
Private mvsp As SVSP
Private mLock As clsLockUI
Private mSCREEN_NO As String

Private Const MODULE_NAME1 = "frmEMSS203"
Private Const SCREEN_ID1 = "EMSS203"
Private Const TITLE_NAME1 = "การโอนย้ายเครื่องจักรกล"

Private Const MODULE_NAME2 = "frmEMSS238"
Private Const SCREEN_ID2 = "EMSS238"
Private Const TITLE_NAME2 = "การรับโอนเครื่องจักรกล"


Private Const CONST_OPTION = "1"
Private Const CD_DOC_DATE = 0
Private Const CD_TRANS_DATE = 1
Private Const CD_AUDIT_DATE = 2
Private Const CD_ACC_DATE = 3
Private Const CD_SENDER_DATE = 4
Private Const CD_STORE_DATE = 7
Private Const CD_HEAD_STORE_DATE = 8
Private Const CD_APPR_DATE = 5
Private Const CD_HEAD_OFF_DATE = 6
Private Const CD_REC_DATE = 9

Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_DOH_NO = 1
Private Const CONST_COL_RENT_GROUP_NAME = 2
Private Const CONST_COL_EQ_MAKE_NAME = 3
Private Const CONST_COL_EQ_CAP_NAME = 4
Private Const CONST_COL_LICENSE_NUM = 5
Private Const CONST_COL_DOH_ID = 6
Private Const CONST_COL_REMARK = 7
Private Const CONST_COL_REMARK_RECIEVE = 8
Private Const CONST_COL_EQ_TYPE_CODE = 9
Private Const CONST_COL_EQ_MAKE_CODE = 10
Private Const CONST_COL_EQ_CAP_CODE = 11
Private Const CONST_COL_TRANS_D_ID = 12
Private Const CONST_COL_EQ_TYPE_NAME = 13
Private Const CONST_COL_RENT_GROUP_CODE = 14
Private Const CONST_COL_ENGINE_CUR_NUM = 15
Private Const CONST_COL_CHASSIS_NUM = 16
Private Const CONST_COL_COUNT = 17

Private Const ROLE_AUDIT = "AD"
Private Const ROLE_ACC = "AC"
Private Const ROLE_SENDER = "SD"
Private Const ROLE_STORE = "ST"
Private Const ROLE_HEAD_STORE = "SH"
Private Const ROLE_APPR = "AP"
Private Const ROLE_HEAD_OFF = "OH"

Private Const FILE_BOOKMARK_DOCUMENT_HEADER = "document-name"
Private Const FILE_BOOKMARK_DOCUMENT_DETAIL = "document-value"

Private Const FILE_BOOKMARK_DATA_HEADER = "detail-name"
Private Const FILE_BOOKMARK_DATA_DETAIL = "detail-value"

Private Enum COL_IMPORT_HEADER
   HEADER_BOOKMARK = 0
   FILE_BUDGET_EQUIP_TYPE
   FILE_DOC_NO
   FILE_DOC_DATE
   FILE_TRANS_DATE
   FROM_ORG_CODE
   TO_ORG_CODE
   AUDIT_NAME
   AUDIT_POS
   AUDIT_DATE
   ACC_NAME
   ACC_POS
   ACC_DATE
   SENDER_NAME
   SENDER_POS
   SENDER_DATE
   APPROVE_NAME
   APPROVE_POS
   APPROVE_DATE
   STORE_NAME
   STORE_POS
   STORE_DATE
   HEAD_STORE_NAME
   HEAD_STORE_POS
   HEAD_STORE_DATE
   HEAD_OFF_NAME
   HEAD_OFF_POS
   HEAD_OFF_DATE
   
   count
End Enum

Private Enum COL_IMPORT_DETAIL
   DETAIL_BOOKMARK = 0
   FILE_DOH_NO
   FILE_REMARK
   FILE_CAUSE_REC
   
   count
End Enum

Private mDOH_NO As String
Private mRENT_GROUP_NAME As String
Private mEQ_MAKE_NAME As String
Private mEQ_CAP_NAME As String
Private mLICENSE_NUM As String
Private mDOH_ID As String
Private mRemark As String
Private mREMARK_RECIEVE As String
Private mENGINE_CUR_NUM  As String
Private mCHASSIS_NUM  As String

Private mRENT_GROUP_CODE As String
Private mEQ_MAKE_CODE As String
Private mEQ_CAP_CODE As String
Private mTRANS_D_ID As String
Private mEQ_TYPE_NAME As String
   
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private iMode As Enum_ScrMode
Private iModeDetail As Enum_ScrMode

Private ORG_ID As String
Private Org_Center As String



Private MODULE_NAME As String
Private SCREEN_ID As String
Private TITLE_NAME As String
Private frmMode As Enum_EQUIP_TRAN
Private mTRANS_ID As String
Private mFROM_ORG_ID As String
Private mTO_ORG_ID As String
Private mFLAG_REC As String

Private mDocNoOld As String
Private mDocNo As String
Private flagEMSS250 As Boolean
Private fMenu As Boolean
Private mBudgetType As String
Private mWarnID As String


Private Const S_FLAG_O_DESC = "จัดทำข้อมูล"
Private Const S_FLAG_S_DESC = "อนุมัติส่งแล้ว"
Private Const S_FLAG_C_DESC = "ตรวจรับแล้ว"
Private Const S_FLAG_O = "O"
Private Const S_FLAG_S = "S"
Private Const S_FLAG_C = "C"

Private mValidateLevel As Long

Public Property Let docNo(val As String)
  mDocNo = val
End Property
Public Property Let From_EMSS250(pFrom As Boolean)
   flagEMSS250 = pFrom
End Property
Public Property Let MENU(pFrom As Boolean)
   fMenu = pFrom
End Property
Public Property Let BudgetType(pFrom As String)
   mBudgetType = pFrom
End Property
Public Property Let WarnID(value As String)
   mWarnID = value
End Property

Public Property Let setSCREEN_ID(value As Enum_EQUIP_TRAN)
   frmMode = value
   If value = Recieve Then
      MODULE_NAME = MODULE_NAME2
      SCREEN_ID = SCREEN_ID2
      TITLE_NAME = TITLE_NAME2
   Else
      MODULE_NAME = MODULE_NAME1
      SCREEN_ID = SCREEN_ID1
      TITLE_NAME = TITLE_NAME1
   End If
   
End Property

Private Sub cboStoreName_Change()
On Error GoTo ErrHandle
   txtStorePos.Text = cboStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStoreName_Click()
On Error GoTo ErrHandle
   txtStorePos.Text = cboStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cboHeadStoreName_Change()
On Error GoTo ErrHandle
   txtHeadStorePos.Text = cboHeadStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadStoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadStoreName_Click()
On Error GoTo ErrHandle
   txtHeadStorePos.Text = cboHeadStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadStoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAuditName_Change()
On Error GoTo ErrHandle
   txtAuditPos.Text = cboAuditName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAuditName_Click()
On Error GoTo ErrHandle
   txtAuditPos.Text = cboAuditName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Change()
On Error GoTo ErrHandle
   txtApprPos.Text = cboApprName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Click()
On Error GoTo ErrHandle
   txtApprPos.Text = cboApprName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAccName_Change()
On Error GoTo ErrHandle
   txtAccPos.Text = cboAccName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAccName_Click()
On Error GoTo ErrHandle
   txtAccPos.Text = cboAccName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadOffName_Change()
On Error GoTo ErrHandle
   txtHeadOffPos.Text = cboHeadOffName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadOffName_Click()
On Error GoTo ErrHandle
   txtHeadOffPos.Text = cboHeadOffName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSenderName_Change()
On Error GoTo ErrHandle
   txtSenderPos.Text = cboSenderName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSenderName_Click()
On Error GoTo ErrHandle
   txtSenderPos.Text = cboSenderName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   iModeDetail = Add
   grdData.row = grdData.ItemCount
   Call SetButtonDetail(iModeDetail)
   Call ClearDetail
   mLock.UnlockUI
   mskDoh_no.SetFocus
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

Private Sub cmdApprSend_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If mFLAG_REC = "O" Then If Not ValidateDataSend Then GoTo BEFORE_EXIT
   If Not Approve_SENDER Then GoTo BEFORE_EXIT
   Call LoadData_GetTransEquip
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableTabSender(False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(MskDate(Index))
   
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

Private Sub cmdDelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not RemoveDetail Then
      iModeDetail = Initial
      Call ClearDetail
   Else
      iModeDetail = Ready
   End If

   Call SetButtonDetail(iModeDetail)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function RemoveDetail() As Boolean
On Error GoTo ErrHandle
RemoveDetail = False
   Dim i As Long
   
   Call mArray.Remove(grdData.row)
   
   For i = 0 To mArray.ItemCount
      mArray(i, CONST_COL_SEQ) = i + 1
   Next i
   
   mGridEX.Rebind
   Call ClearDetail
RemoveDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveDetail")
   Err.Raise gErrhandler.LastErrNo, "RemoveDetail", gErrhandler.LastErrMsg
End Function
Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   
   Call MycmdDelete_Click

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdDelete_Click", gErrhandler.LastErrMsg
End Sub
Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearField
   Call ClearDetail
   Call ClearGrid
   
   mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDetailCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   iModeDetail = Ready
   Call ClearDetail
   Call SetButtonDetail(iModeDetail)
   Call HilightGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function AddDetail() As Boolean
On Error GoTo ErrHandle
   Dim pData() As String
   AddDetail = False
   If Not GetPData(pData) Then GoTo BEFORE_EXIT
   pData(CONST_COL_DOH_NO) = Format_Machine(pData(CONST_COL_DOH_NO))
      
   mArray.Add pData
   mGridEX.Rebind
   AddDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdDetailSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
      
   If Not AddDetail Then GoTo BEFORE_EXIT
   grdData.row = grdData.ItemCount
   Call ClearDetail
   iModeDetail = Add
   Call SetButtonDetail(iModeDetail)
   'Call HilightGrid
   mLock.UnlockUI
   mskDoh_no.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearDetail()
On Error GoTo ErrHandle
   
   
   mDOH_NO = ""
   mRENT_GROUP_NAME = ""
   mEQ_MAKE_NAME = ""
   mEQ_CAP_NAME = ""
   mLICENSE_NUM = ""
   mDOH_ID = ""
   
   mRENT_GROUP_CODE = ""
   mEQ_MAKE_CODE = ""
   mEQ_CAP_CODE = ""
   mTRANS_D_ID = ""
   mEQ_TYPE_NAME = ""
      
   txtRentGroupName.Text = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
       mskDoh_no.Text = gConstMachineFormat9
   Else 'นอกเงินทุน
       mskDoh_no.Text = gConstMachineFormat8
   End If
   txtRemark.Text = ""
   txtRemark_Receive.Text = ""
   lblStatus.Caption = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoc_no_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   If SCREEN_ID = SCREEN_ID1 Then ' ส่ง
      frm.letOption = "1"
   ElseIf SCREEN_ID = SCREEN_ID2 Then ' รับ
      frm.letOption = "2"
   End If
   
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


Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS246_1
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS246_1
   frm.mSERVICE_OPTION = "2"
   frm.mOTHER_DOH_OPTION = "N"
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
      mskDoh_no.Text = frm.DOH_NO
      If Not LoadDOH Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If Not EditDetail Then GoTo BEFORE_EXIT
   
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

Private Function EditDetail() As Boolean
On Error GoTo ErrHandle
EditDetail = False
   Dim pData() As String
   Dim currRow As Long
   
   If Not GetPData(pData) Then GoTo BEFORE_EXIT
   currRow = grdData.row

   
   mArray(currRow, CONST_COL_DOH_NO) = pData(CONST_COL_DOH_NO)
   mArray(currRow, CONST_COL_RENT_GROUP_NAME) = pData(CONST_COL_RENT_GROUP_NAME)
   mArray(currRow, CONST_COL_EQ_MAKE_NAME) = pData(CONST_COL_EQ_MAKE_NAME)
   mArray(currRow, CONST_COL_EQ_CAP_NAME) = pData(CONST_COL_EQ_CAP_NAME)
   mArray(currRow, CONST_COL_LICENSE_NUM) = pData(CONST_COL_LICENSE_NUM)
   mArray(currRow, CONST_COL_DOH_ID) = pData(CONST_COL_DOH_ID)
   mArray(currRow, CONST_COL_REMARK) = pData(CONST_COL_REMARK)
   mArray(currRow, CONST_COL_REMARK_RECIEVE) = pData(CONST_COL_REMARK_RECIEVE)


   mArray(currRow, CONST_COL_EQ_TYPE_CODE) = pData(CONST_COL_EQ_TYPE_CODE)
   mArray(currRow, CONST_COL_EQ_MAKE_CODE) = pData(CONST_COL_EQ_MAKE_CODE)
   mArray(currRow, CONST_COL_EQ_CAP_CODE) = pData(CONST_COL_EQ_CAP_CODE)
   mArray(currRow, CONST_COL_EQ_TYPE_NAME) = pData(CONST_COL_EQ_TYPE_NAME)
   mArray(currRow, CONST_COL_RENT_GROUP_CODE) = pData(CONST_COL_RENT_GROUP_CODE)
   
   
   mArray(currRow, CONST_COL_ENGINE_CUR_NUM) = pData(CONST_COL_ENGINE_CUR_NUM)
   mArray(currRow, CONST_COL_CHASSIS_NUM) = pData(CONST_COL_CHASSIS_NUM)
   
   Call mGridEX.Rebind
   grdData.row = currRow
EditDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   Err.Raise gErrhandler.LastErrNo, "EditDetail", gErrhandler.LastErrMsg
End Function

Private Function GetPData(pData() As String) As Boolean
On Error GoTo ErrHandle
GetPData = False

    ReDim pData(0 To CONST_COL_COUNT) As String
   'pData(CONST_COL_SEQ) = mArray.ItemCount + 1
  ' If Not LoadDOH Then GoTo BEFORE_EXIT
   
   
   pData(CONST_COL_SEQ) = mArray.ItemCount + 1
   pData(CONST_COL_DOH_NO) = mDOH_NO
   pData(CONST_COL_RENT_GROUP_NAME) = mRENT_GROUP_NAME
   pData(CONST_COL_EQ_MAKE_NAME) = mEQ_MAKE_NAME
   pData(CONST_COL_EQ_CAP_NAME) = mEQ_CAP_NAME
   pData(CONST_COL_LICENSE_NUM) = mLICENSE_NUM
   pData(CONST_COL_DOH_ID) = mDOH_ID
   pData(CONST_COL_REMARK) = Trim(txtRemark.Text)
   pData(CONST_COL_REMARK_RECIEVE) = Trim(txtRemark_Receive.Text)


   pData(CONST_COL_EQ_TYPE_CODE) = mRENT_GROUP_CODE
   pData(CONST_COL_EQ_MAKE_CODE) = mEQ_MAKE_CODE
   pData(CONST_COL_EQ_CAP_CODE) = mEQ_CAP_CODE
   pData(CONST_COL_TRANS_D_ID) = mTRANS_D_ID
   pData(CONST_COL_EQ_TYPE_NAME) = mEQ_TYPE_NAME
   pData(CONST_COL_RENT_GROUP_CODE) = mRENT_GROUP_CODE
   
   pData(CONST_COL_ENGINE_CUR_NUM) = mENGINE_CUR_NUM
   pData(CONST_COL_CHASSIS_NUM) = mCHASSIS_NUM

 
GetPData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPData")
   Err.Raise gErrhandler.LastErrNo, "GetPData", gErrhandler.LastErrMsg
End Function
Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   cmdExit.Enabled = False
   
   Dim frm As frmEMSS250

   cmdExit.Enabled = False
   If flagEMSS250 Then
      Set frm = New frmEMSS250
      frm.FrmMainMenu = fMenu
      Load frm
      Call Openform_Child(frm, , True)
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

Private Sub cmdExport_Click()
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Dim frm As frmEMSS204_1
   Dim fName As String
   Dim fPath As String
   Set frm = New frmEMSS204_1
   
   Set mSmtis = New clsSmtis
   
   frm.ENABLE_CHKBOX = False
   frm.fromSCREEN = SCREEN_ID
   Load frm
   frm.show vbModal
   If Not frm.isConFirm Then GoTo BEFORE_EXIT
   If Not frm.isChkBox Then GoTo BEFORE_EXIT
   
   fPath = Mid$(frm.filename, 1, InStrRev(frm.filename, "\"))
   fName = Mid$(frm.filename, InStrRev(frm.filename, "\") + 1)

   If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Template) Then
      If Not mSmtis.RecvFile(frmGhost.SmarTISc1, fPath, fName, gTemplateFileIdE2P126) Then GoTo BEFORE_EXIT
      Call MsgBox(GetMsg(Export_Complete), vbInformation)
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   End If
   
BEFORE_EXIT:
   Set mSmtis = Nothing
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim filename As String
   
   filename = SelectFileImport
   If filename = "" Then GoTo BEFORE_EXIT
   If Not ImportFile(filename) Then GoTo BEFORE_EXIT
   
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

Private Sub cmdOrg_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS229
Dim sData As String

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   
   Load frm
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      mTO_ORG_ID = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskNew_Org_code.Text = Format_Org(sData)
      txtNew_Org_name.Text = frm.gORG_NAME
   End If
   
   mLock.UnlockUI
   If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim mvsp As SVSP
   Dim sData As clsF126
   Dim mReport As clsRptEMSF103
   Set mReport = New clsRptEMSF103
   Set sData = initF126
   
   mReport.C_FORM_NUMBER = "EMSS103"

   Load frmPreview
   Set mvsp = frmPreview.mSVSP
   Set mReport.SetVsp = mvsp
   Set mReport.SetF126 = sData
   
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   End If
   Set mvsp = Nothing
   Set mReport = Nothing
   
   
   
BEFORE_EXIT:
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


Private Function initF126() As clsF126
On Error GoTo ErrHandle
   Dim i As Long
   Dim sData As clsF126
   Dim detail As clsF126Detail
   Set sData = New clsF126
   Set detail = New clsF126Detail
   
   Call sData.Initialize
   
   sData.setIsShowMoney = False
   sData.setDohNo = ""
   sData.setAccDate = DateDMY2YMD(MskDate(CD_ACC_DATE).Text)
   sData.setAccName = cboAccName.Text
   sData.setApprDate = DateDMY2YMD(MskDate(CD_APPR_DATE).Text)
   sData.setApprName = cboApprName.Text
   sData.setAuditDate = DateDMY2YMD(MskDate(CD_AUDIT_DATE).Text)
   sData.setAuditName = cboAuditName.Text
   sData.setCurrentPage = 1
   sData.setDocType = CONST_DOCTYPE_MACHINE
   
   sData.setHeadOffDate = DateDMY2YMD(MskDate(CD_HEAD_OFF_DATE).Text)
   sData.setHeadOffName = cboHeadOffName.Text
   sData.setHeadOffPos = txtHeadOffPos.Text
   sData.setHeadStoredate = DateDMY2YMD(MskDate(CD_HEAD_STORE_DATE).Text)
   sData.setHeadStoreName = cboHeadStoreName.Text
   sData.setSenderDate = DateDMY2YMD(MskDate(CD_SENDER_DATE).Text)
   sData.setSenderName = cboSenderName.Text
   sData.setStoreDate = DateDMY2YMD(MskDate(CD_STORE_DATE).Text)
   sData.setStoreName = cboStoreName.Text
   sData.setIsShowMoney = False
   
   sData.setNewOrgCode = mskNew_Org_code.Text
   sData.setNewOrgName = txtNew_Org_name.Text
   sData.setOldOrgCode = txtOld_Org_id.Text
   sData.setOldOrgName = txtOld_Org_name.Text
   sData.setDocNo = txtDoc_no.Text
   sData.setDocDate = DateDMY2YMD(MskDate(CD_DOC_DATE).Text)

    
   sData.setAuditRole = lblAuditRole.Caption
   sData.setAccRole = lblAccRole.Caption
   sData.setSenderRole = lblSenderRole.Caption
   sData.setApprRole = lblApprRole.Caption
   sData.setHeadOffRole = lblHeadOffRole.Caption
   sData.setStoreRole = lblStoreRole.Caption
   sData.setHeadStoreRole = lblHeadStoreRole.Caption
   sData.IsMachine = True
   detail.setItemCount = mArray.ItemCount
   
   For i = 1 To mArray.ItemCount
      Set detail = New clsF126Detail
      detail.setUnit = "คัน/เครื่อง"
      detail.setMakeCode = mArray(i, CONST_COL_EQ_MAKE_CODE)
      detail.setDOHCode = mArray(i, CONST_COL_DOH_NO)
      detail.GroupName = mArray(i, CONST_COL_RENT_GROUP_NAME)
      detail.makeName = Replace(mArray(i, CONST_COL_EQ_MAKE_NAME), mArray(i, CONST_COL_EQ_MAKE_CODE) & " ", "")
      detail.LicenseNum = mArray(i, CONST_COL_LICENSE_NUM)
      
      
      detail.EngineNum = mArray(i, CONST_COL_ENGINE_CUR_NUM)
      detail.ChassisNum = mArray(i, CONST_COL_CHASSIS_NUM)
      detail.Remark = mArray(i, CONST_COL_REMARK)
      
      
      detail.setItemCount = 1
      Call sData.AddDetail(detail)
   Next i
   Set initF126 = sData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initF126")
   Err.Raise gErrhandler.LastErrNo, "initF126", gErrhandler.LastErrMsg
End Function

Private Sub cmdRecieve_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateDataRecieve Then GoTo BEFORE_EXIT
   If Not Approve_REC Then GoTo BEFORE_EXIT
   iMode = Ready
   Call LoadData_GetTransEquip
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableTabSender(False)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRecieve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   
   If frmMode = SEND Or AddEq Then
      If Not ValidateDataSend(False) Then GoTo BEFORE_EXIT
   ElseIf frmMode = Recieve Then
      If Not ValidateDataRecieve(False) Then GoTo BEFORE_EXIT
   End If
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call Refresh_Tab_Control(Me)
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If SCREEN_ID = "" Then Unload Me
      
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray

   If mBudgetType <> "" Then
      gCurrBudgetEquipType = mBudgetType
   End If

   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   cmdSearch.tag = "SEARCH"
   cmdDoc_no.tag = "SEARCH"
   cmdApprSend.tag = "SEND"
   cmdRecieve.tag = "RECEIVE"
   cmdImport.tag = "IMPORT"
   cmdExport.tag = "EXPORT"
   
   'PRINT
   Call InitForm_Style(Me, True, True, True)
   lblStatus.Caption = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_no.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDoh_no.Mask = gConstMachineMask8
   End If
   mskNew_Org_code.Mask = gConstOrg
   
   
   ORG_ID = gUser.ORG_ID
   Org_Center = gUser.Org_Center
    
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(4).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(5).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(6).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(7).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(8).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(9).Picture = LoadResPicture("CALENDAR", 0)
   
   Call setTab
   Call loadGOfficer
   Call InitGrid
   
   iMode = Initial
   
   If mDocNo <> "" Then
      txtDoc_no.Text = mDocNo
      Call GetTransEquip
   End If
   
   If frmMode = AddEq Then
      iMode = Add
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      
      If Not GetRentTransEq Then
         GoTo BEFORE_EXIT
      End If
      
      Call SetButtonDetail(iModeDetail)
      GoTo BEFORE_EXIT
   ElseIf mDocNo <> "" Then
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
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
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not GetRole Then GoTo BEFORE_EXIT
   
   iMode = Add
   Call ClearField
   Call ClearDetail
   Call ClearGrid
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   mFROM_ORG_ID = gUser.ORG_ID
   txtOld_Org_id.Text = gUser.ORG_CODE & "-" & gUser.Org_SubCode
   txtOld_Org_name.Text = gUser.ORG_NAME
   
   If mFROM_ORG_ID = gUser.ORG_ID Then
      If Trim$(cboAccName.Text) & Trim$(cboApprName.Text) _
          & Trim$(cboAuditName.Text) & Trim$(cboSenderName.Text) = "" Then
         Call GetLastTransOrg
      End If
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   cmdCancel.Enabled = False
   'If frmMode = AddEq Then GoTo BEFORE_EXIT
   If iMode = Add Then
      Call ClearField
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call ClearGrid
      mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
   ElseIf iMode = edit Then
      txtDoc_no.Text = mDocNo
      Call ClearField_NonClear_Docno
      Call GetTransEquip
      
      mDocNo = ""
   End If
     
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   If frmMode = AddEq Then
'      Call Openform_Child(frmEMSS250, , True)
'      Unload Me
'   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   If frmMode = AddEq Then
'      Call Openform_Child(frmEMSS250, , True)
'      Unload Me
'   End If
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetMode(Me, iMode)
   
   If mFLAG_REC = TRANS_EQUIP_FLAG_CLOSE And gUser.IsOrgCenter Then
      Call SetButton(Ready)
      MskDate(1).Enabled = True
      cmdDate(1).Enabled = True
      
      MskDate(9).Enabled = True
      cmdDate(9).Enabled = True
         
      cmdImport.Visible = False
      cmdExport.Visible = False
      
   Else
      Call SetButton(iMode)
   End If
   
   
   Call SaveOld
   
   grdData.row = 1
'   cmdApprSend.enabled = False
'   cmdRecieve.enabled = False
   
   If mTO_ORG_ID = gUser.ORG_ID Then
      If Trim$(cboStoreName.Text) & Trim$(cboHeadStoreName.Text) & Trim$(cboHeadOffName.Text) = "" Then
         Call GetLastTransOrg
      End If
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

Private Sub SaveOld()
On Error GoTo ErrHandle

   mDocNo = Trim$(txtDoc_no.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing

   Set frmEMSS203 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function HilightGrid()
On Error GoTo ErrHandle
   
   
   If mArray.ItemCount < 1 Then GoTo BEFORE_EXIT
   
   mDOH_NO = grdData.value(CONST_COL_DOH_NO + 1)
   mRENT_GROUP_NAME = grdData.value(CONST_COL_RENT_GROUP_NAME + 1)
   mEQ_MAKE_NAME = grdData.value(CONST_COL_EQ_MAKE_NAME + 1)
   mEQ_CAP_NAME = grdData.value(CONST_COL_EQ_CAP_NAME + 1)
   mLICENSE_NUM = grdData.value(CONST_COL_LICENSE_NUM + 1)
   mDOH_ID = grdData.value(CONST_COL_DOH_ID + 1)
   txtRemark.Text = grdData.value(CONST_COL_REMARK + 1)
   txtRemark_Receive.Text = grdData.value(CONST_COL_REMARK_RECIEVE + 1)
   txtRentGroupName.Text = mRENT_GROUP_NAME
   mskDoh_no.Text = mDOH_NO

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid", gErrhandler.LastErrMsg
End Function
Private Sub grdData_Click()
On Error GoTo ErrHandle


   If iModeDetail = Initial Then GoTo BEFORE_EXIT
   If grdData.RowCount <> 1 Then GoTo BEFORE_EXIT
   Call HilightGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle


   If iModeDetail = edit Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   Call HilightGrid


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(MskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_no_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If iMode <> Add Or iMode <> edit Then GoTo BEFORE_EXIT
   mDOH_ID = ""
   mRENT_GROUP_NAME = ""
   mEQ_MAKE_NAME = ""
   mEQ_CAP_NAME = ""
   mLICENSE_NUM = ""
   mRemark = ""
   mREMARK_RECIEVE = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDoh_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function GetDataintomskDoh_no() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sDOH_ID As String

   GetDataintomskDoh_no = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If mskDoh_no.Text = sFormat Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT

   If Not LoadDOH() Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   GetDataintomskDoh_no = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintomskDoh_no")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDoh_no", gErrhandler.LastErrMsg
End Function
Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False
   
   If Not Validate_MskMachine(mskDoh_no, True, Label41(0).Caption) Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function
Private Sub mskNew_Org_code_Change()
On Error GoTo ErrHandle

   txtNew_Org_name.Text = ""
   mTO_ORG_ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNew_Org_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNew_Org_code_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskNew_Org_code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNew_Org_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNew_Org_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mskNew_Org_code.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskNew_Org_code, , Label8(0).Caption) Then mLock.UnlockUI: If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg Then mLock.UnlockUI: If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskNew_Org_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   tab1.Visible = False
   tab2.Visible = False
   tab3.Visible = False
   Select Case Index
         Case 0
            tab1.Visible = True
         Case 1
            tab2.Visible = True
         Case 2
            tab3.Visible = True
   End Select



BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_Change()
On Error GoTo ErrHandle

   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call ClearField_NonClear_Docno
   Call ClearDetail
   mArray.Clear
   mGridEX.Rebind
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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
   If Not mLock.lockUI Then
      Exit Sub
   End If



   If Trim$(txtDoc_no.Text) = "" Then GoTo BEFORE_EXIT
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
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
               If obj.Name = txtRemark.Name Then
                  obj.Locked = True
               End If
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Enabled = False
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
               obj.Text = ClearMskEd(obj)
            End If
         Next obj
         cmdDoc_no.Enabled = cBoolTag(cmdDoc_no.tag)
         cmdDoh_id.Enabled = False
         cmdDate(0).Enabled = False
         cmdDate(1).Enabled = False
         cmdOrg_id.Enabled = False
         iModeDetail = Initial
         cmdApprSend.Enabled = False
         cmdRecieve.Enabled = False
         cmdImport.Visible = cBoolTag(cmdImport)
         cmdExport.Visible = cBoolTag(cmdExport)
         cmdExport.top = 6720
         
      Case Add
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = txtRemark.Name Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = True
               obj.Text = ClearMskEd(obj)
            End If
         Next obj
         cmdDoc_no.Enabled = False
         cmdDoh_id.Enabled = True
         cmdDate(0).Enabled = True
         cmdDate(1).Enabled = True
         cmdOrg_id.Enabled = True
         txtDoc_no.Locked = False
         txtDoc_no.Enabled = True
         If frmMode <> AddEq Then
            mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
         End If
         cmdImport.Visible = False
         cmdExport.Visible = False
         iModeDetail = Ready
         
      Case edit
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = txtRemark.Name Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = True
            End If
            
         Next obj
         
         txtDoc_no.Locked = False
         cmdDoc_no.Enabled = False
         cmdDoh_id.Enabled = True
         cmdDate(0).Enabled = True
         cmdDate(1).Enabled = True
         cmdOrg_id.Enabled = True
         mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
         cmdImport.Visible = False
         cmdExport.Visible = False
         iModeDetail = Ready
         
      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = txtRemark.Name Then
                  obj.Locked = True
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
            End If
         Next obj
         cmdDoc_no.Enabled = cBoolTag(cmdDoc_no.tag)
         cmdDoh_id.Enabled = True
         cmdDoh_id.Enabled = False
         cmdDate(0).Enabled = False
         cmdDate(1).Enabled = False
         cmdOrg_id.Enabled = False
         txtDoc_no.Locked = False
         txtDoc_no.Enabled = True
         cmdImport.Visible = cBoolTag(cmdImport)
         cmdExport.Visible = cBoolTag(cmdExport)
         cmdExport.top = 6720
         
          If mFLAG_REC = TRANS_EQUIP_FLAG_CLOSE And gUser.IsOrgCenter Then
            iModeDetail = edit
          Else
            iModeDetail = Initial
         End If
         
   End Select
   Call SetButtonDetail(iModeDetail)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonDetail(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case p_iActMode
      Case Initial
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDelDetail.Enabled = False
         
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         mskDoh_no.Enabled = False
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         
         MskDate(CD_ACC_DATE).Enabled = False
         MskDate(CD_APPR_DATE).Enabled = False
         MskDate(CD_AUDIT_DATE).Enabled = False
         MskDate(CD_HEAD_OFF_DATE).Enabled = False
         MskDate(CD_SENDER_DATE).Enabled = False
         MskDate(CD_STORE_DATE).Enabled = False
         MskDate(CD_HEAD_STORE_DATE).Enabled = False
         cmdDate(CD_ACC_DATE).Enabled = False
         cmdDate(CD_APPR_DATE).Enabled = False
         cmdDate(CD_AUDIT_DATE).Enabled = False
         cmdDate(CD_HEAD_OFF_DATE).Enabled = False
         cmdDate(CD_SENDER_DATE).Enabled = False
         cmdDate(CD_STORE_DATE).Enabled = False
         cmdDate(CD_HEAD_STORE_DATE).Enabled = False
         
         cboAccName.Locked = True
         cboApprName.Locked = True
         cboAuditName.Locked = True
         cboHeadOffName.Locked = True
         cboHeadStoreName.Locked = True
         cboSenderName.Locked = True
         cboStoreName.Locked = True
         
         txtAccPos.Locked = True
         txtApprPos.Locked = True
         txtAuditPos.Locked = True
         txtHeadOffPos.Locked = True
         txtHeadStorePos.Locked = True
         txtSenderPos.Locked = True
         txtStorePos.Locked = True
         
         cmdDoh_id.Enabled = False
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         grdData.Enabled = True
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         
      Case Add
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDelDetail.Enabled = False
         
         cmdEditDetail.Visible = False
         cmdDelDetail.Visible = False
         
         cmdDetailCancel.Visible = True
         cmdDetailSave.Visible = True
         
 
         mskDoh_no.Enabled = True
         
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         
         MskDate(CD_ACC_DATE).Enabled = True
         MskDate(CD_APPR_DATE).Enabled = True
         MskDate(CD_AUDIT_DATE).Enabled = True
         MskDate(CD_HEAD_OFF_DATE).Enabled = True
         MskDate(CD_SENDER_DATE).Enabled = True
         MskDate(CD_STORE_DATE).Enabled = True
         MskDate(CD_HEAD_STORE_DATE).Enabled = True
         
         cmdDate(CD_ACC_DATE).Enabled = True
         cmdDate(CD_APPR_DATE).Enabled = True
         cmdDate(CD_AUDIT_DATE).Enabled = True
         cmdDate(CD_HEAD_OFF_DATE).Enabled = True
         cmdDate(CD_SENDER_DATE).Enabled = True
         cmdDate(CD_STORE_DATE).Enabled = True
         cmdDate(CD_HEAD_STORE_DATE).Enabled = True

         cboAccName.Locked = False
         cboApprName.Locked = False
         cboAuditName.Locked = False
         cboHeadOffName.Locked = False
         cboHeadStoreName.Locked = False
         cboSenderName.Locked = False
         cboStoreName.Locked = False
         
                  
         txtAccPos.Enabled = True
         txtApprPos.Enabled = True
         txtAuditPos.Enabled = True
         txtHeadOffPos.Enabled = True
         txtHeadStorePos.Enabled = True
         txtSenderPos.Enabled = True
         txtStorePos.Enabled = True

         txtRemark.Locked = False
         txtRemark_Receive.Locked = False
         
         cmdDoh_id.Enabled = True
         grdData.Enabled = False
         
     Case edit
         cmdAddDetail.Enabled = True
         cmdEditDetail.Enabled = True
         cmdDelDetail.Enabled = True
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         mskDoh_no.Enabled = True
         
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         
         MskDate(CD_ACC_DATE).Enabled = True
         MskDate(CD_APPR_DATE).Enabled = True
         MskDate(CD_AUDIT_DATE).Enabled = True
         MskDate(CD_HEAD_OFF_DATE).Enabled = True
         MskDate(CD_SENDER_DATE).Enabled = True
         MskDate(CD_STORE_DATE).Enabled = True
         MskDate(CD_HEAD_STORE_DATE).Enabled = True
         
         cmdDate(CD_ACC_DATE).Enabled = True
         cmdDate(CD_APPR_DATE).Enabled = True
         cmdDate(CD_AUDIT_DATE).Enabled = True
         cmdDate(CD_HEAD_OFF_DATE).Enabled = True
         cmdDate(CD_SENDER_DATE).Enabled = True
         cmdDate(CD_STORE_DATE).Enabled = True
         cmdDate(CD_HEAD_STORE_DATE).Enabled = True
         
         cboAccName.Enabled = True
         cboApprName.Enabled = True
         cboAuditName.Enabled = True
         cboHeadOffName.Enabled = True
         cboHeadStoreName.Enabled = True
         cboSenderName.Enabled = True
         cboStoreName.Enabled = True
                  
         txtAccPos.Enabled = True
         txtApprPos.Enabled = True
         txtAuditPos.Enabled = True
         txtHeadOffPos.Enabled = True
         txtHeadStorePos.Enabled = True
         txtSenderPos.Enabled = True
         txtStorePos.Enabled = True
       
         
         txtRemark.Locked = False
         txtRemark_Receive.Locked = False
         
         cmdDoh_id.Enabled = True
         grdData.Enabled = False
         
     Case Ready
         cmdAddDetail.Enabled = True
         
         If grdData.RowCount > 0 Then
            cmdEditDetail.Enabled = True
            cmdDelDetail.Enabled = True
         Else
            cmdEditDetail.Enabled = False
            cmdDelDetail.Enabled = False
         End If
         
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         mskDoh_no.Enabled = False
         txtRemark.Locked = False
         txtRemark_Receive.Locked = True
         
         MskDate(CD_ACC_DATE).Enabled = False
         MskDate(CD_APPR_DATE).Enabled = False
         MskDate(CD_AUDIT_DATE).Enabled = False
         MskDate(CD_HEAD_OFF_DATE).Enabled = False
         MskDate(CD_SENDER_DATE).Enabled = False
         MskDate(CD_STORE_DATE).Enabled = False
         MskDate(CD_HEAD_STORE_DATE).Enabled = False
         
         cmdDate(CD_ACC_DATE).Enabled = False
         cmdDate(CD_APPR_DATE).Enabled = False
         cmdDate(CD_AUDIT_DATE).Enabled = False
         cmdDate(CD_HEAD_OFF_DATE).Enabled = False
         cmdDate(CD_SENDER_DATE).Enabled = False
         cmdDate(CD_STORE_DATE).Enabled = False
         cmdDate(CD_HEAD_STORE_DATE).Enabled = False
         
         cboAccName.Enabled = True
         cboApprName.Enabled = True
         cboAuditName.Enabled = True
         cboHeadOffName.Enabled = True
         cboHeadStoreName.Enabled = True
         cboSenderName.Enabled = True
         cboStoreName.Enabled = True
         
         txtAccPos.Enabled = True
         txtApprPos.Enabled = True
         txtAuditPos.Enabled = True
         txtHeadOffPos.Enabled = True
         txtHeadStorePos.Enabled = True
         txtSenderPos.Enabled = True
         txtStorePos.Enabled = True
       
         cmdDoh_id.Enabled = False
         mskDoh_no.Enabled = False
         grdData.Enabled = True
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         
   End Select
   Call ChkSendRecMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setButtonDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkSendRecMode()
On Error GoTo ErrHandle
   Dim msg As String
   
   
   If frmMode = Recieve Then
      
      cmdRecieve.Enabled = cBoolTag(cmdRecieve.tag) And (iMode = edit)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And mTO_ORG_ID = gUser.ORG_ID And (iMode = Ready)
      Call EnableTabSender(False)
      Call EnableTabRecieve(True And (iMode = edit))

      If mFLAG_REC = TRANS_EQUIP_FLAG_CLOSE Then
         cmdEdit.Enabled = False
      End If
      
      cmdAddDetail.Enabled = False
      cmdDelDetail.Enabled = False
      cmdAdd.Visible = False
         
      MskDate(CD_DOC_DATE).Enabled = False
      MskDate(CD_TRANS_DATE).Enabled = False
   
      cmdDate(CD_DOC_DATE).Enabled = False
      cmdDate(CD_TRANS_DATE).Enabled = False
      
   Else
      cmdApprSend.Enabled = cBoolTag(cmdApprSend.tag) And (iMode = edit)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And mFROM_ORG_ID = gUser.ORG_ID And (iMode = Ready)
      
      Select Case mFLAG_REC
         Case TRANS_EQUIP_FLAG_SEND:
            Call EnableTabSender(False)
            cmdAddDetail.Enabled = False
            cmdEditDetail.Enabled = False
            cmdDelDetail.Enabled = False
         Case TRANS_EQUIP_FLAG_OPEN, "":
            Call EnableTabSender(True And (iMode = edit Or iMode = Add))
      End Select
      
      Call EnableTabRecieve(False)
   End If
   
   

   Select Case mFLAG_REC
      Case TRANS_EQUIP_FLAG_CLOSE:
            msg = S_FLAG_C_DESC
            cmdEdit.Enabled = False
            cmdRecieve.Enabled = False
            cmdApprSend.Enabled = False
            cmdAddDetail.Enabled = False
            cmdEditDetail.Enabled = False
            cmdDelDetail.Enabled = False
            mskDoh_no.Enabled = False
            cmdDoh_id.Enabled = False
            cmdDelete.Enabled = False
            If gUser.IsOrgCenter And frmMode = Recieve Then
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And (iMode = Ready)
               cmdEdit.Visible = iMode = Ready
            End If
      Case TRANS_EQUIP_FLAG_SEND:
            msg = S_FLAG_S_DESC
            cmdApprSend.Caption = "ยกเลิกอนุมัติส่งเครื่องจักรกล"
            
      Case TRANS_EQUIP_FLAG_OPEN:
            msg = S_FLAG_O_DESC
            cmdApprSend.Caption = "อนุมัติส่งเครื่องจักรกล"
      Case Else: msg = ""
   End Select
   
   
   If msg <> "" Then msg = "สถานะ : " & msg
   lblStatus.Caption = msg
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkSendRecMode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub EnableTabSender(value As Boolean)
On Error GoTo ErrHandle

   If mFLAG_REC <> "" And mFLAG_REC <> TRANS_EQUIP_FLAG_OPEN And mFLAG_REC <> TRANS_EQUIP_FLAG_SEND Then
      value = False
      cmdApprSend.Enabled = False
   End If
   
   MskDate(CD_ACC_DATE).Enabled = value
   MskDate(CD_APPR_DATE).Enabled = value
   MskDate(CD_AUDIT_DATE).Enabled = value
   MskDate(CD_SENDER_DATE).Enabled = value
   cmdDate(CD_ACC_DATE).Enabled = value
   cmdDate(CD_APPR_DATE).Enabled = value
   cmdDate(CD_AUDIT_DATE).Enabled = value
   cmdDate(CD_SENDER_DATE).Enabled = value
   If value And (iModeDetail = Ready) Then

      mskDoh_no.Enabled = False
      cmdDoh_id.Enabled = False

   Else
      txtRemark.Locked = Not value
      
      mskDoh_no.Enabled = value
      cmdDoh_id.Enabled = value
      
   End If
   
   cboAccName.Locked = Not value
   cboApprName.Locked = Not value
   cboAuditName.Locked = Not value
   cboSenderName.Locked = Not value

   txtAccPos.Locked = Not value
   txtApprPos.Locked = Not value
   txtAuditPos.Locked = Not value
   txtSenderPos.Locked = Not value
     
         
         
BEFORE_EXIT:
 
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableTabSender")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub EnableTabRecieve(value As Boolean)
On Error GoTo ErrHandle
   
   If mFLAG_REC <> "" And mFLAG_REC <> TRANS_EQUIP_FLAG_SEND Then
      value = False
      cmdRecieve.Enabled = False
   End If
   
   If mFLAG_REC = TRANS_EQUIP_FLAG_CLOSE And gUser.IsOrgCenter And iMode = edit Then
            MskDate(CD_STORE_DATE).Enabled = True
            MskDate(CD_HEAD_STORE_DATE).Enabled = True
            MskDate(CD_REC_DATE).Enabled = True
            cmdDate(CD_STORE_DATE).Enabled = True
            cmdDate(CD_HEAD_STORE_DATE).Enabled = True
            cmdDate(CD_REC_DATE).Enabled = True
           
           
            cboStoreName.Locked = False
            cboHeadStoreName.Locked = False
            txtHeadStorePos.Locked = False
            txtStorePos.Locked = False
            
            cmdDate(CD_HEAD_OFF_DATE).Enabled = True
            MskDate(CD_HEAD_OFF_DATE).Enabled = True
            txtHeadOffPos.Locked = False
            cboHeadOffName.Locked = False
   Else
         MskDate(CD_STORE_DATE).Enabled = value
         MskDate(CD_HEAD_STORE_DATE).Enabled = value
         MskDate(CD_REC_DATE).Enabled = value
         cmdDate(CD_STORE_DATE).Enabled = value
         cmdDate(CD_HEAD_STORE_DATE).Enabled = value
         cmdDate(CD_REC_DATE).Enabled = value
      
         If value And (iModeDetail = Ready) Then
            txtRemark_Receive.Locked = False
         Else
            txtRemark_Receive.Locked = Not value
         End If
         cboStoreName.Locked = Not value
         cboHeadStoreName.Locked = Not value
         txtHeadStorePos.Locked = Not value
         txtStorePos.Locked = Not value
         
         cmdDate(CD_HEAD_OFF_DATE).Enabled = value
         MskDate(CD_HEAD_OFF_DATE).Enabled = value
         txtHeadOffPos.Locked = Not value
         cboHeadOffName.Locked = Not value
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableTabRecieve")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
          obj.Text = ""
      End If
      If (TypeOf obj Is ComboSelect) Then
          obj.TextClear
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = MskDate(0).Name Or obj.Name = MskDate(1).Name Then
            obj.Text = "__/__/____"
         ElseIf obj.Name = mskDoh_no.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
            obj.tag = ""
         ElseIf obj.Name = mskNew_Org_code.Name Then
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
      If (TypeOf obj Is ComboSelect) Then
          obj.TextClear
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = MskDate(0).Name Or obj.Name = MskDate(1).Name Then
            obj.Text = "__/__/____"
         ElseIf obj.Name = mskDoh_no.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
            obj.tag = ""
         ElseIf obj.Name = mskNew_Org_code.Name Then
            obj.Text = gConstOrgFormat
         End If
      End If
   Next obj
   mTRANS_ID = "": mDOH_ID = ""
   mFROM_ORG_ID = "": mTO_ORG_ID = ""
   mFLAG_REC = ""
   mLock.UnlockUI: If txtDoc_no.Enabled And txtDoc_no.Visible Then txtDoc_no.SetFocus
   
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

   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mLock.UnlockUI
   'If txtDoc_no.enabled Then txtDoc_no.SetFocus
   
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
Dim tmpstr As String
Dim sData As String
Dim sDOC_NO As String
Dim pData() As String
Dim sOption As String
Dim cls As clsPipeData
Dim i As Long

LoadData_GetTransEquip = False

   mFLAG_REC = ""
   
   sDOC_NO = Trim$(txtDoc_no.Text)
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
'1 = หน้าส่ง
'2 = หน้ารับ

   sOption = IIf(frmMode = Recieve, "2", "1")
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_GetTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , Label1(0).Caption) Then GoTo BEFORE_EXIT

   'Output Data
   mTRANS_ID = gSASc.SASDGetValue(rcode, "TRANS_ID")  'รหัสอ้างอิงการโอนย้ายเครื่องจักร
   MskDate(0).Text = UserDateToThai(gSASc.SASDGetValue(rcode, "DOC_DATE"))       ' วันที่จัดทำ
   MskDate(1).Text = UserDateToThai(gSASc.SASDGetValue(rcode, "TRANS_DATE"))   ' วันที่โอนย้าย
   tmpstr = gSASc.SASDGetValue(rcode, "REC_DATE")
   If tmpstr <> "" Then MskDate(CD_REC_DATE).Text = UserDateToThai(tmpstr)     ' วันที่รับเครื่องจักร
   txtUpdate_Rec_Date.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_REC_DATETIME"))  ' วันที่บันทึกรับโอนเครื่องจักร
   mskNew_Org_code.Text = Format_Org(gSASc.SASDGetValue(rcode, "REC_ORG")) ' รหัสหน่วยงานที่รับโอน
   txtNew_Org_name.Text = gSASc.SASDGetValue(rcode, "REC_NAME")  ' ชื่อหน่วยงานที่รับโอน
   mFROM_ORG_ID = gSASc.SASDGetValue(rcode, "FROM_ORG_ID")  ' รหัสอ้างอิงหน่วยงานที่โอนย้าย
   txtOld_Org_id.Text = Format_Org(gSASc.SASDGetValue(rcode, "TRANS_ORG")) ' รหัสหน่วยงานที่โอนย้าย
   txtOld_Org_name.Text = gSASc.SASDGetValue(rcode, "TRANS_NAME")  ' ชื่อหน่วยงานที่โอนย้าย
   mTO_ORG_ID = gSASc.SASDGetValue(rcode, "TO_ORG_ID")  ' รหัสอ้างอิงหน่วยงานที่รับโอน
   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   
      
   lblAccRole.Caption = gSASc.SASDGetValue(rcode, "P126_ACC_ROLE")
   lblApprRole.Caption = gSASc.SASDGetValue(rcode, "P126_APPR_ROLE")
   lblAuditRole.Caption = gSASc.SASDGetValue(rcode, "P126_AUDIT_ROLE")
   lblHeadOffRole.Caption = gSASc.SASDGetValue(rcode, "P126_HEAD_OFF_ROLE")
   lblHeadStoreRole.Caption = gSASc.SASDGetValue(rcode, "P126_HEAD_STORE_ROLE")
   lblSenderRole.Caption = gSASc.SASDGetValue(rcode, "P126_SENDER_ROLE")
   lblStoreRole.Caption = gSASc.SASDGetValue(rcode, "P126_STORE_ROLE")


   cboAccName.roleName = lblAccRole.Caption
   cboApprName.roleName = lblApprRole.Caption
   cboAuditName.roleName = lblAuditRole.Caption
   cboHeadOffName.roleName = lblHeadOffRole.Caption
   cboSenderName.roleName = lblSenderRole.Caption
   cboStoreName.roleName = lblStoreRole.Caption
   cboHeadStoreName.roleName = lblHeadStoreRole.Caption
   

   mFLAG_REC = gSASc.SASDGetValue(rcode, "FLAG_REC")
   
   
   cboAuditName.Text = gSASc.SASDGetValue(rcode, "P126_AUDIT_NAME")
   txtAuditPos.Text = gSASc.SASDGetValue(rcode, "P126_AUDIT_POS")
   tmpstr = gSASc.SASDGetValue(rcode, "P126_AUDIT_DATE")
   If tmpstr <> "" Then MskDate(CD_AUDIT_DATE).Text = ThaiDate(tmpstr)
   
   cboAccName.Text = gSASc.SASDGetValue(rcode, "P126_ACC_NAME")
   txtAccPos.Text = gSASc.SASDGetValue(rcode, "P126_ACC_POS")
   tmpstr = gSASc.SASDGetValue(rcode, "P126_ACC_DATE")
   If tmpstr <> "" Then MskDate(CD_ACC_DATE).Text = ThaiDate(tmpstr)
   
   cboSenderName.Text = gSASc.SASDGetValue(rcode, "P126_SENDER_NAME")
   txtSenderPos.Text = gSASc.SASDGetValue(rcode, "P126_SENDER_POS")
   tmpstr = gSASc.SASDGetValue(rcode, "P126_SENDER_DATE")
   If tmpstr <> "" Then MskDate(CD_SENDER_DATE).Text = ThaiDate(tmpstr)
   
   cboStoreName.Text = gSASc.SASDGetValue(rcode, "P126_STORE_NAME")
   txtStorePos.Text = gSASc.SASDGetValue(rcode, "P126_STORE_POS")
   tmpstr = gSASc.SASDGetValue(rcode, "P126_STORE_DATE")
   If tmpstr <> "" Then MskDate(CD_STORE_DATE).Text = ThaiDate(tmpstr)
   
   cboHeadStoreName.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_STORE_NAME")
   txtHeadStorePos.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_STORE_POS")
   tmpstr = gSASc.SASDGetValue(rcode, "P126_HEAD_STORE_DATE")
   If tmpstr <> "" Then MskDate(CD_HEAD_STORE_DATE).Text = ThaiDate(tmpstr)
   
   cboApprName.Text = gSASc.SASDGetValue(rcode, "P126_APPR_NAME")
   txtApprPos.Text = gSASc.SASDGetValue(rcode, "P126_APPR_POS")
   tmpstr = gSASc.SASDGetValue(rcode, "P126_APPR_DATE")
   If tmpstr <> "" Then MskDate(CD_APPR_DATE).Text = ThaiDate(tmpstr)
   
   cboHeadOffName.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_OFF_NAME")
   txtHeadOffPos.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_OFF_POS")
   tmpstr = gSASc.SASDGetValue(rcode, "P126_HEAD_OFF_DATE")
   If tmpstr <> "" Then MskDate(CD_HEAD_OFF_DATE).Text = ThaiDate(tmpstr)
   
   
   RowCount = val(SASDGetValue(gSASc, rcode, "ROW_COUNT"))
   
   If RowCount < 0 Then LoadData_GetTransEquip = True: GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT


   Call cls.SetValue(CONST_COL_TRANS_D_ID, "TRANS_D_ID")
   Call cls.SetValue(CONST_COL_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONST_COL_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONST_COL_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_COL_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(CONST_COL_EQ_MAKE_NAME, "EQ_MAKE_NAME")
   Call cls.SetValue(CONST_COL_EQ_MAKE_CODE, "EQ_MAKE_CODE")
   Call cls.SetValue(CONST_COL_REMARK, "REMARK")
   Call cls.SetValue(CONST_COL_REMARK_RECIEVE, "CAUSE_REC")
   Call cls.SetValue(CONST_COL_EQ_CAP_CODE, "EQ_CAP_CODE")
   Call cls.SetValue(CONST_COL_EQ_CAP_NAME, "EQ_CAP_NAME")
   Call cls.SetValue(CONST_COL_LICENSE_NUM, "LICENSE_NUM")
   Call cls.SetValue(CONST_COL_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_COL_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   
   Call cls.SetValue(CONST_COL_ENGINE_CUR_NUM, "ENGINE_CUR_NUM")
   Call cls.SetValue(CONST_COL_CHASSIS_NUM, "COL_CHASSIS_NUM")


   mArray.Clear
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To RowCount - 1
      pData(CONST_COL_SEQ) = i + 1
      pData(CONST_COL_DOH_NO) = Format_Machine(cls.GetValue(CONST_COL_DOH_NO))
      pData(CONST_COL_EQ_TYPE_NAME) = cls.GetValue(CONST_COL_EQ_TYPE_NAME)
      pData(CONST_COL_EQ_MAKE_NAME) = cls.GetValue(CONST_COL_EQ_MAKE_NAME)
      pData(CONST_COL_EQ_CAP_NAME) = cls.GetValue(CONST_COL_EQ_CAP_NAME)
      pData(CONST_COL_LICENSE_NUM) = cls.GetValue(CONST_COL_LICENSE_NUM)
      pData(CONST_COL_DOH_ID) = cls.GetValue(CONST_COL_DOH_ID)
      pData(CONST_COL_REMARK) = cls.GetValue(CONST_COL_REMARK)
      pData(CONST_COL_REMARK_RECIEVE) = cls.GetValue(CONST_COL_REMARK_RECIEVE)
      pData(CONST_COL_EQ_TYPE_CODE) = cls.GetValue(CONST_COL_EQ_TYPE_CODE)
      pData(CONST_COL_EQ_MAKE_CODE) = cls.GetValue(CONST_COL_EQ_MAKE_CODE)
      pData(CONST_COL_EQ_CAP_CODE) = cls.GetValue(CONST_COL_EQ_CAP_CODE)
      pData(CONST_COL_TRANS_D_ID) = cls.GetValue(CONST_COL_TRANS_D_ID)
      
      pData(CONST_COL_RENT_GROUP_NAME) = cls.GetValue(CONST_COL_RENT_GROUP_NAME)
      pData(CONST_COL_RENT_GROUP_CODE) = cls.GetValue(CONST_COL_RENT_GROUP_CODE)
      
      pData(CONST_COL_ENGINE_CUR_NUM) = cls.GetValue(CONST_COL_ENGINE_CUR_NUM)
      pData(CONST_COL_CHASSIS_NUM) = cls.GetValue(CONST_COL_CHASSIS_NUM)
      
      pData(CONST_COL_RENT_GROUP_NAME) = pData(CONST_COL_EQ_TYPE_CODE) & "-" & pData(CONST_COL_RENT_GROUP_CODE) & " " & pData(CONST_COL_RENT_GROUP_NAME)
      pData(CONST_COL_EQ_MAKE_NAME) = pData(CONST_COL_EQ_MAKE_CODE) & " " & pData(CONST_COL_EQ_MAKE_NAME)
      pData(CONST_COL_EQ_CAP_NAME) = pData(CONST_COL_EQ_CAP_CODE) & " " & pData(CONST_COL_EQ_CAP_NAME)
      
      mArray.Add pData
   Next i
   mGridEX.Rebind
   LoadData_GetTransEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_GetTransEquip")
   Err.Raise gErrhandler.LastErrNo, "LoadData_GetTransEquip", gErrhandler.LastErrMsg
End Function

Private Function ValidateName_Pos_Date(lbl As Label, Name As ComboSelect, pos As SmartTextBox, sDate As MaskEdBox, Optional require As Boolean = True, Optional mfrmMode As Enum_EQUIP_TRAN = SEND) As Boolean
On Error GoTo ErrHandle
   ValidateName_Pos_Date = False
   
   mValidateLevel = 0
   
   If Name.Text = "" And require Then
      Call GetResMsg(0, GetMsg(Missing_Data, lbl.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mValidateLevel = 1
      GoTo BEFORE_EXIT
   End If
   
   If Trim(pos.Text) = "" And require Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง " & lbl.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mValidateLevel = 2
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(sDate.Text, require, , lbl.Caption & " ลงวันที่ ", , False) Then
      mValidateLevel = 3
      GoTo BEFORE_EXIT
   End If

   
   ValidateName_Pos_Date = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateName_Pos_date")
   Err.Raise gErrhandler.LastErrNo, "ValidateName_Pos_date", gErrhandler.LastErrMsg
End Function

Private Function ValidateDataSend(Optional bRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   ValidateDataSend = False
   
   mValidateLevel = 0
   If Not ValidateName_Pos_Date(lblAuditRole, cboAuditName, txtAuditPos, MskDate(CD_AUDIT_DATE), bRequire) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      If mValidateLevel = 1 Then
         If cboAuditName.Enabled Then cboAuditName.SetFocus
      ElseIf mValidateLevel = 2 Then
         If txtAuditPos.Enabled Then txtAuditPos.SetFocus
      ElseIf mValidateLevel = 3 Or mValidateLevel = 4 Then
         If MskDate(CD_AUDIT_DATE).Enabled Then MskDate(CD_AUDIT_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateName_Pos_Date(lblAccRole, cboAccName, txtAccPos, MskDate(CD_ACC_DATE), bRequire) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      If mValidateLevel = 1 Then
         If cboAccName.Enabled Then cboAccName.SetFocus
      ElseIf mValidateLevel = 2 Then
         If txtAccPos.Enabled Then txtAccPos.SetFocus
      ElseIf mValidateLevel = 3 Or mValidateLevel = 4 Then
         If MskDate(CD_ACC_DATE).Enabled Then MskDate(CD_ACC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mValidateLevel = 0
   If Not ValidateName_Pos_Date(lblSenderRole, cboSenderName, txtSenderPos, MskDate(CD_SENDER_DATE), bRequire) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      If mValidateLevel = 1 Then
         If cboSenderName.Enabled Then cboSenderName.SetFocus
      ElseIf mValidateLevel = 2 Then
         If txtSenderPos.Enabled Then txtSenderPos.SetFocus
      ElseIf mValidateLevel = 3 Or mValidateLevel = 4 Then
         If MskDate(CD_SENDER_DATE).Enabled Then MskDate(CD_SENDER_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(MskDate(CD_TRANS_DATE).Text, MskDate(CD_SENDER_DATE).Text, "วันที่โอนย้าย", lblSenderRole.Caption & " ลงวันที่ ", , False) Then
      Call GetResMsg(0, " วันที่ (" & lblSenderRole.Caption & ") ต้องไม่น้อยกว่าวันที่โอนย้าย ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      If MskDate(CD_SENDER_DATE).Enabled Then
         MskDate(CD_SENDER_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateName_Pos_Date(lblApprRole, cboApprName, txtApprPos, MskDate(CD_APPR_DATE), bRequire) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      If mValidateLevel = 1 Then
         If cboApprName.Enabled Then cboApprName.SetFocus
      ElseIf mValidateLevel = 2 Then
         If txtApprPos.Enabled Then txtApprPos.SetFocus
      ElseIf mValidateLevel = 3 Or mValidateLevel = 4 Then
         If MskDate(CD_APPR_DATE).Enabled Then MskDate(CD_APPR_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   
   If frmMode = SEND Or frmMode = AddEq Then
      If Not cls.AddCombo(cboAuditName) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboAuditName.Enabled Then cboAuditName.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not cls.AddCombo(cboAccName) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboAccName.Enabled Then cboAccName.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not cls.AddCombo(cboSenderName) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboSenderName.Enabled Then cboSenderName.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not cls.AddCombo(cboApprName) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboApprName.Enabled Then cboApprName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.IsDupplicate(1) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboAuditName.Enabled Then cboAuditName.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not cls.IsDupplicate(2) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboAccName.Enabled Then cboAccName.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not cls.IsDupplicate(3) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboSenderName.Enabled Then cboSenderName.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not cls.IsDupplicate(4) Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If cboApprName.Enabled Then cboApprName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      
      If Not cls.Validate() Then GoTo BEFORE_EXIT
   End If
   ValidateDataSend = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataSend")
   Err.Raise gErrhandler.LastErrNo, "ValidateDataSend", gErrhandler.LastErrMsg
End Function

Private Function ValidateDataRecieve(Optional chkNullName As Boolean = True, Optional bRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
ValidateDataRecieve = False
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
      
   
   If mFLAG_REC = TRANS_EQUIP_FLAG_CLOSE And gUser.IsOrgCenter Then
      ValidateDataRecieve = True
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(MskDate(CD_REC_DATE).Text, True, , "วันที่รับโอน ", , False) Then
      mLock.UnlockUI: If MskDate(CD_REC_DATE).Enabled Then MskDate(CD_REC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(MskDate(CD_TRANS_DATE).Text, MskDate(CD_REC_DATE).Text, Label2(5).Caption, "วันที่รับโอน ", False) Then
      mLock.UnlockUI: If MskDate(CD_REC_DATE).Enabled Then MskDate(CD_REC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateName_Pos_Date(lblStoreRole, cboStoreName, txtStorePos, MskDate(CD_STORE_DATE), chkNullName, Recieve) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If mValidateLevel = 1 Then
         If cboStoreName.Enabled Then cboStoreName.SetFocus
      ElseIf mValidateLevel = 2 Then
         If txtStorePos.Enabled Then txtStorePos.SetFocus
      ElseIf mValidateLevel = 3 Or mValidateLevel = 4 Then
         If MskDate(CD_STORE_DATE).Enabled Then MskDate(CD_STORE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Not ValidateDateFromTo(MskDate(CD_REC_DATE).Text, MskDate(CD_STORE_DATE).Text, "วันที่โอนย้าย", lblStoreRole.Caption & " ลงวันที่ ", , False) Then
      Call GetResMsg(0, " วันที่ (" & lblStoreRole.Caption & ") ต้องไม่น้อยกว่าวันที่รับโอน", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(CD_STORE_DATE).Enabled Then MskDate(CD_STORE_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateName_Pos_Date(lblHeadStoreRole, cboHeadStoreName, txtHeadStorePos, MskDate(CD_HEAD_STORE_DATE), chkNullName, Recieve) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If mValidateLevel = 1 Then
         If cboHeadStoreName.Enabled Then cboHeadStoreName.SetFocus
      ElseIf mValidateLevel = 2 Then
         If txtHeadStorePos.Enabled Then txtHeadStorePos.SetFocus
      ElseIf mValidateLevel = 3 Or mValidateLevel = 4 Then
         If MskDate(CD_HEAD_STORE_DATE).Enabled Then MskDate(CD_HEAD_STORE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not ValidateName_Pos_Date(lblHeadOffRole, cboHeadOffName, txtHeadOffPos, MskDate(CD_HEAD_OFF_DATE), chkNullName, Recieve) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If mValidateLevel = 1 Then
         If cboHeadOffName.Enabled Then cboHeadOffName.SetFocus
      ElseIf mValidateLevel = 2 Then
         If txtHeadOffPos.Enabled Then txtHeadOffPos.SetFocus
      ElseIf mValidateLevel = 3 Or mValidateLevel = 4 Then
         If MskDate(CD_HEAD_OFF_DATE).Enabled Then MskDate(CD_HEAD_OFF_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   
   If Not cls.AddCombo(cboStoreName) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If cboStoreName.Enabled Then cboStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboHeadStoreName) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If cboHeadStoreName.Enabled Then cboHeadStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboHeadOffName) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If cboHeadOffName.Enabled Then cboHeadOffName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.IsDupplicate(1) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If cboStoreName.Enabled Then cboStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.IsDupplicate(2) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If cboHeadStoreName.Enabled Then cboHeadStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.IsDupplicate(3) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If cboHeadOffName.Enabled Then cboHeadOffName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
ValidateDataRecieve = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataRecieve")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Trim$(txtDoc_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(MskDate(CD_DOC_DATE).Text, True, , Label2(0).Caption, , True) Then
      mLock.UnlockUI: If MskDate(CD_DOC_DATE).Enabled Then MskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(MskDate(CD_TRANS_DATE).Text, True, , Label2(5).Caption, , True) Then
      mLock.UnlockUI: If MskDate(CD_TRANS_DATE).Enabled Then MskDate(CD_TRANS_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If DateCompare(MskDate(CD_DOC_DATE).Text, MskDate(CD_TRANS_DATE).Text) < 0 Then
      Call GetResMsg(0, "ข้อมูล" & Label2(0).Caption & "มากกว่า" & Label2(5).Caption & "ไม่ได้โปรดระบุใหม่" _
         , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If MskDate(CD_DOC_DATE).Enabled Then MskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   
   If mskNew_Org_code.Text = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label8(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtNew_Org_name.Text = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label8(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskNew_Org_code, True, Label8(0).Caption) Then
      mLock.UnlockUI: If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataOrg Then mLock.UnlockUI: If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus: GoTo BEFORE_EXIT

   If Trim$(mFROM_ORG_ID) = Trim$(mTO_ORG_ID) Then
      Call GetResMsg(0, "ข้อมูลต้นสังกัดใหม่ไม่ถูกต้อง เนื่องจากมีค่าเท่ากับเจ้าของต้นสังกัดเดิม", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskNew_Org_code.Enabled Then mskNew_Org_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล อย่างน้อย 1 รายการ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDoh_no.Enabled Then
         Call stbDetail.Click_Tab(0)
         mskDoh_no.SetFocus
      Else
         If cmdAddDetail.Visible And cmdAddDetail.Enabled Then cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
     
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function LoadDataOrg() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   sDataOrg = Format_Org(mskNew_Org_code.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , Label8(0).Caption) Then mTO_ORG_ID = "": GoTo BEFORE_EXIT

   'Output Data
   mTO_ORG_ID = ""
   mTO_ORG_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   txtNew_Org_name.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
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

   pSASD = gSASc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_InsTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DOC_NO") > 0 Then
         If txtDoc_no.Enabled Then txtDoc_no.SetFocus
      ElseIf InStr(pMsg, "DOC_DATE") > 0 Then
         If MskDate(0).Enabled Then MskDate(0).SetFocus
      ElseIf InStr(pMsg, "TRANS_DATE") > 0 Then
         If MskDate(1).Enabled Then MskDate(1).SetFocus
      ElseIf InStr(pMsg, "DOH_ID") > 0 Then
         If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      End If
   End If
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT


InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False


   pSASD = gSASc.SASDAlloc
   'Input Data

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "U") Then GoTo BEFORE_EXIT
   If frmMode = SEND Or frmMode = AddEq Then
      If Not CallService(gSASc, "E2_UpdTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   ElseIf frmMode = Recieve Then
      If mFLAG_REC = TRANS_EQUIP_FLAG_CLOSE And gUser.IsOrgCenter Then
         If Not CallService(gSASc, "E2_UpdRecDate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      Else
         If Not CallService(gSASc, "E2_UpdRecTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      End If
   
      
   End If
   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT



UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

Dim sTRANS_ID As String: Dim sDOH_ID As String

DeleteData = False

   sTRANS_ID = Trim$(mTRANS_ID)
   sDOH_ID = Trim$(mDOH_ID)

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT



   If Not CallService(gSASc, "E2_DelTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function


Private Function LoadDataMskDoh_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDoh_no As String
Dim sMonth As String
Dim i As Long
   LoadDataMskDoh_id = False
   
   mDOH_ID = ""

   sDoh_no = Trim$(Format_Machine(Trim$(mskDoh_no.Text), False))

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , Label41(0).Caption) Then GoTo BEFORE_EXIT

   'Output Data
   
   mDOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID")

   LoadDataMskDoh_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMskDoh_id", gErrhandler.LastErrMsg
End Function

Private Sub setTab()
On Error GoTo ErrHandle
   stbDetail.AddMenu ("รายละเอียดเครื่องจักรกล")
   stbDetail.AddMenu ("ลงชื่อผู้โอน")
   stbDetail.AddMenu ("ลงชื่อผู้รับโอน")
   stbDetail.ShowMenu
   
   tab1.Width = fraMain.Width
   tab2.Width = fraMain.Width
   tab3.Width = fraMain.Width
   tab1.Height = fraMain.Height
   tab2.Height = fraMain.Height
   tab3.Height = fraMain.Height
   
   tab1.top = 0
   tab1.Left = 0
   tab2.top = 0
   tab2.Left = 0
   tab3.top = 0
   tab3.Left = 0
   
   tab1.BackColor = COLOR_TAB_PANEL
   tab2.BackColor = COLOR_TAB_PANEL
   tab3.BackColor = COLOR_TAB_PANEL
   
   
   stbDetail.Selected(0) = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub loadGOfficer()
On Error GoTo ErrHandle

   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   Dim ctrl As control

   For Each ctrl In Me.Controls
      If TypeOf ctrl Is ComboSelect Then
         ctrl.Clone = gCboOfficer
         ctrl.LockLevel = cbsOffice
      End If
   Next ctrl
   
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadGOfficer")
   Err.Raise gErrhandler.LastErrNo, "loadGOfficer", gErrhandler.LastErrMsg
End Sub


Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

Dim sBUDGET_YEAR As String: Dim sDOC_NO As String
Dim sDOC_DATE As String: Dim sTRANS_DATE As String: Dim sREC_DATE As String
Dim sDOH_ID As String: Dim sFROM_ORG_ID As String
Dim sTO_ORG_ID As String: Dim sREMARK As String
Dim sTRANS_ID As String
Dim sAUDIT_POS As String: Dim sAUDIT_DATE As String: Dim sACC_NAME As String
Dim sACC_POS As String: Dim sACC_DATE As String: Dim sSENDER_NAME As String
Dim sSENDER_POS As String: Dim sSENDER_DATE As String: Dim sSTORE_NAME As String
Dim sSTORE_POS As String: Dim sSTORE_DATE As String: Dim sHEAD_STORE_NAME As String
Dim sHEAD_STORE_POS As String: Dim sHEAD_STORE_DATE As String: Dim sAPPR_NAME As String
Dim sAPPR_POS As String: Dim sAPPR_DATE As String: Dim sHEAD_OFF_NAME As String
Dim sHEAD_OFF_POS As String: Dim sHEAD_OFF_DATE As String: Dim sAUDIT_NAME As String
Dim sREMARK_REC As String: Dim sTRANS_D_ID As String: Dim sDoh_no As String
Dim i As Long

AddVar = True


   
   sTRANS_ID = Trim$(mTRANS_ID)
   sDOC_NO = Trim$(txtDoc_no.Text)
   sDOC_DATE = Trim$(DateDMY2YMD(Trim$(MskDate(0).Text)))
   sTRANS_DATE = Trim$(DateDMY2YMD(Trim$(MskDate(1).Text)))
   sREC_DATE = DateDMY2YMD(Trim$(MskDate(CD_REC_DATE).Text))
   sDOH_ID = Trim$(mDOH_ID)
   sFROM_ORG_ID = Trim$(mFROM_ORG_ID)
   sTO_ORG_ID = Trim$(mTO_ORG_ID)
   sREMARK = Trim$(txtRemark.Text)
   
   sBUDGET_YEAR = Trim$(GetBudgetYear(Trim$(MskDate(1).Text))) 'budget_year เอามาจา trans_date
    
   sAUDIT_NAME = cboAuditName.Text
   sAUDIT_POS = txtAuditPos.Text
   sAUDIT_DATE = MskDate(CD_AUDIT_DATE).Text
   sACC_NAME = cboAccName.Text
   sACC_POS = txtAccPos.Text
   sACC_DATE = MskDate(CD_ACC_DATE).Text
   sSENDER_NAME = cboSenderName.Text
   sSENDER_POS = txtSenderPos.Text
   sSENDER_DATE = MskDate(CD_SENDER_DATE).Text
   sSTORE_NAME = cboStoreName.Text
   sSTORE_POS = txtStorePos.Text
   sSTORE_DATE = MskDate(CD_STORE_DATE).Text
   sHEAD_STORE_NAME = cboHeadStoreName.Text
   sHEAD_STORE_POS = txtHeadStorePos.Text
   sHEAD_STORE_DATE = MskDate(CD_HEAD_STORE_DATE).Text
   sAPPR_NAME = cboApprName.Text
   sAPPR_POS = txtApprPos.Text
   sAPPR_DATE = MskDate(CD_APPR_DATE).Text
   sHEAD_OFF_NAME = cboHeadOffName.Text
   sHEAD_OFF_POS = txtHeadOffPos.Text
   sHEAD_OFF_DATE = MskDate(CD_HEAD_OFF_DATE).Text

   sAUDIT_DATE = DateDMY2YMD(sAUDIT_DATE)
   sACC_DATE = DateDMY2YMD(sACC_DATE)
   sSENDER_DATE = DateDMY2YMD(sSENDER_DATE)
   sSTORE_DATE = DateDMY2YMD(sSTORE_DATE)
   sHEAD_STORE_DATE = DateDMY2YMD(sHEAD_STORE_DATE)
   sAPPR_DATE = DateDMY2YMD(sAPPR_DATE)
   sHEAD_OFF_DATE = DateDMY2YMD(sHEAD_OFF_DATE)
   
   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TRANS_DATE", sTRANS_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REC_DATE", sREC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_ID", sFROM_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", sTO_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_AUDIT_NAME", sAUDIT_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_AUDIT_POS", sAUDIT_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_AUDIT_DATE", sAUDIT_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_ACC_NAME", sACC_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_ACC_POS", sACC_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_ACC_DATE", sACC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_SENDER_NAME", sSENDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_SENDER_POS", sSENDER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_SENDER_DATE", sSENDER_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_STORE_NAME", sSTORE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_STORE_POS", sSTORE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_STORE_DATE", sSTORE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_STORE_NAME", sHEAD_STORE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_STORE_POS", sHEAD_STORE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_STORE_DATE", sHEAD_STORE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_APPR_NAME", sAPPR_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_APPR_POS", sAPPR_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_APPR_DATE", sAPPR_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_OFF_NAME", sHEAD_OFF_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_OFF_POS", sHEAD_OFF_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_OFF_DATE", sHEAD_OFF_DATE) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "P126_AUDIT_ROLE", lblAuditRole.Caption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_ACC_ROLE", lblAccRole.Caption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_SENDER_ROLE", lblSenderRole.Caption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_APPR_ROLE", lblApprRole.Caption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_OFF_ROLE", lblHeadOffRole.Caption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_STORE_ROLE", lblStoreRole.Caption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "P126_HEAD_STORE_ROLE", lblHeadStoreRole.Caption) Then GoTo BEFORE_EXIT

   For i = 0 To mArray.ItemCount - 1
   
      sDOH_ID = Trim$(mArray(i + 1, CONST_COL_DOH_ID))
      sREMARK = Trim$(mArray(i + 1, CONST_COL_REMARK))
      sREMARK_REC = Trim$(mArray(i + 1, CONST_COL_REMARK_RECIEVE))
      sTRANS_D_ID = Trim$(mArray(i + 1, CONST_COL_TRANS_D_ID))
      sDoh_no = Format_Machine(Trim(mArray(i + 1, CONST_COL_DOH_NO)), False)
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", sDoh_no, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", sDOH_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", sREMARK, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "CAUSE_REC", sREMARK_REC, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "TRANS_D_ID", sTRANS_D_ID, i) Then GoTo BEFORE_EXIT
   Next i
   If Not SASDAddVar(gSASc, pSASD, "DETAIL_COUNT", i) Then GoTo BEFORE_EXIT

AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สมรรถนะเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK_RECIEVE", 2, jgexAlignCenter, , , False)
  
   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONST_COL_COUNT)

   Call mGridEX.InitObject(grdData, mArray, , False)
    
   grdData.Columns(CONST_COL_SEQ + 1).Width = 615
   grdData.Columns(CONST_COL_DOH_NO + 1).Width = 1770
   grdData.Columns(CONST_COL_RENT_GROUP_NAME + 1).Width = 2565
   grdData.Columns(CONST_COL_EQ_MAKE_NAME + 1).Width = 1575
   grdData.Columns(CONST_COL_EQ_CAP_NAME + 1).Width = 2775
   grdData.Columns(CONST_COL_LICENSE_NUM + 1).Width = 1485
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadDOH() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pData() As String
   Dim sDohNo As String
   Dim sFormat As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   LoadDOH = False
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If mskDoh_no.Text = sFormat Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   
   sDohNo = Trim$(Format_Machine(Trim$(mskDoh_no.Text), False))
   
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDohNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , "หมายเลขเครื่องจักรกล") Then mTO_ORG_ID = "": GoTo BEFORE_EXIT

   'Output Data
   
   pData(CONST_COL_SEQ) = mArray.ItemCount + 1
   mDOH_NO = gSASc.SASDGetValue(rcode, "DOH_NO")
   mRENT_GROUP_NAME = gSASc.SASDGetValue(rcode, "EQ_TYPE_CODE") & "-" & gSASc.SASDGetValue(rcode, "RENT_GROUP_CODE") & " " & gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   mEQ_MAKE_NAME = gSASc.SASDGetValue(rcode, "EQ_MAKE_CODE") & " " & gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   mEQ_CAP_NAME = gSASc.SASDGetValue(rcode, "EQ_CAP_CODE") & " " & gSASc.SASDGetValue(rcode, "EQ_CAP_NAME")
   mLICENSE_NUM = gSASc.SASDGetValue(rcode, "LICENSE_NUM")
   
   mENGINE_CUR_NUM = gSASc.SASDGetValue(rcode, "ENGINE_CUR_NUM")
   mCHASSIS_NUM = gSASc.SASDGetValue(rcode, "CHASSIS_NUM")
   
   mDOH_ID = gSASc.SASDGetValue(rcode, "DOH_ID")
   
   txtRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   
'   mArray.Add pData
'   mGridEX.Rebind
'
   LoadDOH = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDOH")
   Err.Raise gErrhandler.LastErrNo, "LoadDOH", gErrhandler.LastErrMsg
End Function


Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim tmpIndex As Long

ValidateDetail = False
   

   If Not ValidateData_Doh Then
     ' Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mDOH_ID = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If



   If iModeDetail = edit Then ValidateDetail = True: GoTo BEFORE_EXIT
   
   tmpIndex = grdData.row
   i = 1
   For i = i To grdData.RowCount
      If mDOH_ID = mArray(i, CONST_COL_DOH_ID) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskDoh_no.Enabled Then mskDoh_no.SetFocus
         GoTo BEFORE_EXIT
      End If
   Next i

   grdData.row = tmpIndex

   
ValidateDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function
Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Approve_SENDER() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String


Approve_SENDER = False

   
   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If mFLAG_REC = TRANS_EQUIP_FLAG_SEND Then
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "C") Then GoTo BEFORE_EXIT
   ElseIf mFLAG_REC = TRANS_EQUIP_FLAG_OPEN Then
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E2_UpdTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

Approve_SENDER = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Approve_SENDER")
   Err.Raise gErrhandler.LastErrNo, "Approve_SENDER", gErrhandler.LastErrMsg
End Function



Private Function Approve_REC() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String


Approve_REC = False

   
   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "R") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_UpdRecTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

Approve_REC = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Approve_REC")
   Err.Raise gErrhandler.LastErrNo, "Approve_REC", gErrhandler.LastErrMsg
End Function

Private Function GetLastTransOrg() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim serviceOPtion As String

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If mFROM_ORG_ID = gUser.ORG_ID Then
      serviceOPtion = "O"
   ElseIf mTO_ORG_ID = gUser.ORG_ID Then
      serviceOPtion = "N"
   End If
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", serviceOPtion) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_GetLastTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , False, Label8(0).Caption) Then GoTo BEFORE_EXIT
   




   If mFROM_ORG_ID = gUser.ORG_ID Then
      cboAuditName.Text = gSASc.SASDGetValue(rcode, "P126_AUDIT_NAME")
      txtAuditPos.Text = gSASc.SASDGetValue(rcode, "P126_AUDIT_POS")
      cboAccName.Text = gSASc.SASDGetValue(rcode, "P126_ACC_NAME")
      txtAccPos.Text = gSASc.SASDGetValue(rcode, "P126_ACC_POS")
      cboSenderName.Text = gSASc.SASDGetValue(rcode, "P126_SENDER_NAME")
      txtSenderPos.Text = gSASc.SASDGetValue(rcode, "P126_SENDER_POS")
      cboApprName.Text = gSASc.SASDGetValue(rcode, "P126_APPR_NAME")
      txtApprPos.Text = gSASc.SASDGetValue(rcode, "P126_APPR_POS")

   ElseIf mTO_ORG_ID = gUser.ORG_ID Then
      cboStoreName.Text = gSASc.SASDGetValue(rcode, "P126_STORE_NAME")
      txtStorePos.Text = gSASc.SASDGetValue(rcode, "P126_STORE_POS")
      cboHeadStoreName.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_STORE_NAME")
      txtHeadStorePos.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_STORE_POS")
      cboHeadOffName.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_OFF_NAME")
      txtHeadOffPos.Text = gSASc.SASDGetValue(rcode, "P126_HEAD_OFF_POS")
   End If
   
   GetLastTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLastTransOrg")
   Err.Raise gErrhandler.LastErrNo, "GetLastTransOrg", gErrhandler.LastErrMsg
End Function

Private Function GetRole() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim roleCOde As String

   GetRole = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_LstP126Position", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
    If Not SASDShow_Return_Get(gSASc, rcode, , , , "ตำแหน่ง") Then mTO_ORG_ID = "": GoTo BEFORE_EXIT

   'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")



   RowCount = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   For i = 0 To RowCount
      roleCOde = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
      Select Case roleCOde
         Case ROLE_ACC: lblAccRole.Caption = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
         Case ROLE_APPR: lblApprRole.Caption = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
         Case ROLE_AUDIT:     lblAuditRole.Caption = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
         Case ROLE_HEAD_OFF:    lblHeadOffRole.Caption = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
         Case ROLE_HEAD_STORE:   lblHeadStoreRole.Caption = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
         Case ROLE_SENDER:  lblSenderRole.Caption = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
         Case ROLE_STORE: lblStoreRole.Caption = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
      
      End Select
      
   Next i
   
   cboAccName.roleName = lblAccRole.Caption
   cboApprName.roleName = lblApprRole.Caption
   cboAuditName.roleName = lblAuditRole.Caption
   cboHeadOffName.roleName = lblHeadOffRole.Caption
   cboHeadOffName.roleName = lblHeadStoreRole.Caption
   cboSenderName.roleName = lblSenderRole.Caption
   cboStoreName.roleName = lblStoreRole.Caption
   
   GetRole = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRole")
   Err.Raise gErrhandler.LastErrNo, "GetRole", gErrhandler.LastErrMsg
End Function

Private Function GetRentTransEq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strTmp As String
   
   Dim pData(CONST_COL_COUNT) As String
   Dim cls As clsPipeData
   Dim lngRowCount As Long
   Dim i As Long
   
   GetRentTransEq = False
   
   strServiceName = "E2_GetRentTransEq"
   
   mArray.Clear
   mGridEX.Rebind
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "WARN_ID", mWarnID) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   
   mFROM_ORG_ID = gUser.ORG_ID
   txtOld_Org_id.Text = gUser.ORG_CODE & "-" & gUser.Org_SubCode
   txtOld_Org_name.Text = gUser.ORG_NAME
   
   mTO_ORG_ID = SASDGetValue(gSASc, lngSout, "TO_ORG_ID")
   mskNew_Org_code.Text = Format_Org(SASDGetValue(gSASc, lngSout, "TO_ORG_CODE"))
   txtNew_Org_name.Text = SASDGetValue(gSASc, lngSout, "TO_ORG_NAME")
   
   Set cls = New clsPipeData
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   
   If lngRowCount <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   With cls
      If Not .init(gSASc, Enum_PipeType.ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_COL_DOH_ID, "DOH_ID")
      Call .SetValue(CONST_COL_DOH_NO, "DOH_NO")
      Call .SetValue(CONST_COL_EQ_TYPE_CODE, "EQ_TYPE_CODE")
      Call .SetValue(CONST_COL_EQ_TYPE_NAME, "EQ_TYPE_NAME")
      Call .SetValue(CONST_COL_RENT_GROUP_CODE, "RENT_GROUP_CODE")
      Call .SetValue(CONST_COL_RENT_GROUP_NAME, "RENT_GROUP_NAME")
      Call .SetValue(CONST_COL_EQ_MAKE_CODE, "EQ_MAKE_CODE")
      Call .SetValue(CONST_COL_EQ_MAKE_NAME, "EQ_MAKE_NAME")
      Call .SetValue(CONST_COL_EQ_CAP_CODE, "EQ_CAP_CODE")
      Call .SetValue(CONST_COL_EQ_CAP_NAME, "EQ_CAP_NAME")
      Call .SetValue(CONST_COL_LICENSE_NUM, "LICENSE_NUM")
      
      mArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_COL_SEQ) = i + 1
         pData(CONST_COL_DOH_ID) = .GetValue(CONST_COL_DOH_ID)
         pData(CONST_COL_DOH_NO) = Format_Machine(.GetValue(CONST_COL_DOH_NO))
         pData(CONST_COL_EQ_TYPE_CODE) = .GetValue(CONST_COL_EQ_TYPE_CODE)
         pData(CONST_COL_EQ_TYPE_NAME) = .GetValue(CONST_COL_EQ_TYPE_NAME)
         pData(CONST_COL_RENT_GROUP_CODE) = .GetValue(CONST_COL_RENT_GROUP_CODE)
         pData(CONST_COL_RENT_GROUP_NAME) = .GetValue(CONST_COL_RENT_GROUP_NAME)
         pData(CONST_COL_EQ_MAKE_CODE) = .GetValue(CONST_COL_EQ_MAKE_CODE)
         pData(CONST_COL_EQ_MAKE_NAME) = .GetValue(CONST_COL_EQ_MAKE_NAME)
         pData(CONST_COL_EQ_CAP_CODE) = .GetValue(CONST_COL_EQ_CAP_CODE)
         pData(CONST_COL_EQ_CAP_NAME) = .GetValue(CONST_COL_EQ_CAP_NAME)
         pData(CONST_COL_LICENSE_NUM) = .GetValue(CONST_COL_LICENSE_NUM)
         
         mArray.Add (pData)
      Next i
      
      mGridEX.Rebind
      
   End With
   
   GetRentTransEq = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetRentTransEq")
   Err.Raise gErrhandler.LastErrNo, "GetRentTransEq", gErrhandler.LastErrMsg
End Function

Private Function SelectFileImport() As String
On Error GoTo ErrHandle

   exportToPdf.filename = ""
   exportToPdf.DialogTitle = "ระบุชื่อ File"
   exportToPdf.InitDir = gAppPathReport
   exportToPdf.DefaultExt = "csv"
   exportToPdf.Flags = cdlOFNOverwritePrompt
   exportToPdf.Filter = "CSV (*.csv)|*.csv"
   exportToPdf.FilterIndex = 1
   exportToPdf.ShowOpen
   
   SelectFileImport = exportToPdf.filename
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFileImport")
   Err.Raise gErrhandler.LastErrNo, "SelectFileImport", gErrhandler.LastErrMsg
End Function

Private Function ImportFile(path As String) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim sTmpTransDate As String
Dim sTmpDohNo As String
Dim i As Long
Dim rcode As Long
Dim countHeader As Long
Dim countDetail As Long
Dim pSASD As Long
Dim arrData As Collection
Dim FileData As TextStream
Dim cls As clsImportFile
Set cls = New clsImportFile

   ImportFile = False

   If Not cls.OpenFile(path, FileData, COL_IMPORT_HEADER.count) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT
   
   Set arrData = cls.data
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   countHeader = 0
   countDetail = 0
   
   For i = 1 To arrData.count
      ReDim pData(COL_IMPORT_HEADER.count) As String
      pData = arrData(i)
      
      If pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = "" Then
         GoTo NEXT_LOOP
      ElseIf pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_DOCUMENT_DETAIL Then
         If Not ValidateHeader(pData, i) Then GoTo BEFORE_EXIT
         sTmpDohNo = pData(COL_IMPORT_HEADER.FILE_DOC_NO)
         If Not SASDAddVar_Array(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DOC_NO", sTmpDohNo, countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.FILE_DOC_DATE)), countHeader) Then GoTo BEFORE_EXIT
         sTmpTransDate = pData(COL_IMPORT_HEADER.FILE_TRANS_DATE)
         If Not SASDAddVar_Array(gSASc, pSASD, "TRANS_DATE", DateDMY2YMD(sTmpTransDate), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "FROM_ORG_CODE", pData(COL_IMPORT_HEADER.FROM_ORG_CODE), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "TO_ORG_CODE", pData(COL_IMPORT_HEADER.TO_ORG_CODE), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "BUDGET_YEAR", Trim$(GetBudgetYear(Trim$(sTmpTransDate))), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_AUDIT_NAME", pData(COL_IMPORT_HEADER.AUDIT_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_AUDIT_POS", pData(COL_IMPORT_HEADER.AUDIT_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_AUDIT_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.AUDIT_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_ACC_NAME", pData(COL_IMPORT_HEADER.ACC_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_ACC_POS", pData(COL_IMPORT_HEADER.ACC_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_ACC_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.ACC_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_SENDER_NAME", pData(COL_IMPORT_HEADER.SENDER_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_SENDER_POS", pData(COL_IMPORT_HEADER.SENDER_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_SENDER_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.SENDER_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_APPR_NAME", pData(COL_IMPORT_HEADER.APPROVE_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_APPR_POS", pData(COL_IMPORT_HEADER.APPROVE_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_APPR_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.APPROVE_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_STORE_NAME", pData(COL_IMPORT_HEADER.STORE_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_STORE_POS", pData(COL_IMPORT_HEADER.STORE_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_STORE_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.STORE_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_HEAD_STORE_NAME", pData(COL_IMPORT_HEADER.HEAD_STORE_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_HEAD_STORE_POS", pData(COL_IMPORT_HEADER.HEAD_STORE_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_HEAD_STORE_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEAD_STORE_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_HEAD_OFF_NAME", pData(COL_IMPORT_HEADER.HEAD_OFF_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_HEAD_OFF_POS", pData(COL_IMPORT_HEADER.HEAD_OFF_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "P126_HEAD_OFF_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEAD_OFF_DATE)), countHeader) Then GoTo BEFORE_EXIT

         If countHeader > 0 Then
            If Not SASDAddVar_Array(gSASc, pSASD, "RECORD_COUNT_D", countDetail, countHeader - 1) Then GoTo BEFORE_EXIT
         End If
         
         countHeader = countHeader + 1
         countDetail = 0
         
         GoTo NEXT_LOOP
      ElseIf pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_DATA_DETAIL Then
         If Not ValidateFileDetail(pData, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO[" & countHeader - 1 & "]", Format_Machine(pData(COL_IMPORT_DETAIL.FILE_DOH_NO), False), countDetail) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "REMARK[" & countHeader - 1 & "]", pData(COL_IMPORT_DETAIL.FILE_REMARK), countDetail) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "CAUSE_REC[" & countHeader - 1 & "]", pData(COL_IMPORT_DETAIL.FILE_CAUSE_REC), countDetail) Then GoTo BEFORE_EXIT
         
         countDetail = countDetail + 1
         
         GoTo NEXT_LOOP
      End If
NEXT_LOOP:
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", countHeader) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "RECORD_COUNT_D", countDetail, countHeader - 1) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_ImpTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   Call ClearField_NonClear_Docno
   Call ClearDetail
   mArray.Clear
   mGridEX.Rebind
   txtDoc_no.Text = sTmpDohNo
   If Not LoadData_GetTransEquip Then Call ClearField_NonClear_Docno: GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

   ImportFile = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function

Private Function ValidateHeader(data() As String, row As Long) As Boolean
On Error GoTo ErrHandle
Dim strMsg As String

   ValidateHeader = False
   
   strMsg = " บรรทัดที่ " & row + 1 & " "
   
   If data(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเงินเครื่องจักรกล " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If data(COL_IMPORT_HEADER.FILE_DOC_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ใบโอนย้าย " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If data(COL_IMPORT_HEADER.FILE_DOC_DATE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ลงวันที่ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(data(COL_IMPORT_HEADER.FILE_DOC_DATE), True, , "ลงวันที่ " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If
   
   If data(COL_IMPORT_HEADER.FILE_TRANS_DATE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่โอนย้าย " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(data(COL_IMPORT_HEADER.FILE_TRANS_DATE), True, , "วันที่โอนย้าย " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Org_FullCode(data(COL_IMPORT_HEADER.FROM_ORG_CODE), "รหัสศูนย์เครื่องจักรกลเดิม " & strMsg) Then GoTo BEFORE_EXIT
   
   If Not Validate_Org_FullCode(data(COL_IMPORT_HEADER.TO_ORG_CODE), "รหัสศูนย์เครื่องจักรกลใหม่ " & strMsg) Then GoTo BEFORE_EXIT
   
   If Format_Org(gUser.ORG_FULLCODE) <> data(COL_IMPORT_HEADER.FROM_ORG_CODE) Then
      ValidateHeader = True
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Name_Pos_Date(data, "ผู้ตรวจทาน " & strMsg, COL_IMPORT_HEADER.AUDIT_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "ผู้ลงบัญชีจ่าย  " & strMsg, COL_IMPORT_HEADER.ACC_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "ผู้ส่งมอบ " & strMsg, COL_IMPORT_HEADER.SENDER_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "ผู้อนุมัติ " & strMsg, COL_IMPORT_HEADER.APPROVE_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "เจ้าหน้าที่พัสดุ " & strMsg, COL_IMPORT_HEADER.STORE_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "หัวหน้าพัสดุ " & strMsg, COL_IMPORT_HEADER.HEAD_STORE_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "หัวหน้าหน่วยงาน " & strMsg, COL_IMPORT_HEADER.HEAD_OFF_NAME) Then GoTo BEFORE_EXIT
   
   ValidateHeader = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHeader")
   Err.Raise gErrhandler.LastErrNo, "ValidateHeader", gErrhandler.LastErrMsg
End Function

Private Function Validate_Name_Pos_Date(data() As String, strMsg As String, Index As Long) As Boolean
On Error GoTo ErrHandle
   Validate_Name_Pos_Date = False

   If data(Index) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If data(Index + 1) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(data(Index + 2), True, , "ลงวันที่ " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If
   
   Validate_Name_Pos_Date = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Name_Pos_Date")
   Err.Raise gErrhandler.LastErrNo, "Validate_Name_Pos_Date", gErrhandler.LastErrMsg
End Function

Private Function ValidateFileDetail(data() As String, row As Long) As Boolean
On Error GoTo ErrHandle
Dim strMsg As String

   strMsg = " บรรทัดที่ " & row + 1 & " "
   
   If Not Validate_Machine(data(COL_IMPORT_DETAIL.FILE_DOH_NO), , "หมายเลขเครื่องจักรกล" & strMsg) Then GoTo BEFORE_EXIT

   ValidateFileDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileDetail", gErrhandler.LastErrMsg
End Function
