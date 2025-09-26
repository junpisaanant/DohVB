VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS608 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7590
   ClientLeft      =   450
   ClientTop       =   2220
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7590
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSearch1 
      Caption         =   "ค้นหารหัสพัสดุ"
      Height          =   375
      Left            =   7380
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1560
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3000
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8775
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4455
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลทะเบียนพัสดุ"
      Height          =   6675
      Left            =   0
      TabIndex        =   30
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdView2 
         Caption         =   "..."
         Height          =   300
         Left            =   4680
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   675
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5160
         Style           =   1  'Graphical
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   4620
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   225
         Left            =   4140
         TabIndex        =   7
         Top             =   4665
         Width           =   795
      End
      Begin VB.CommandButton cmdView1 
         Caption         =   "..."
         Height          =   300
         Left            =   6120
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1020
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9645
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtUserModify 
         Height          =   315
         Left            =   6345
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   6300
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
      Begin EMS.SmartTextBox txtDateCreate 
         Height          =   315
         Left            =   3705
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtUserCreate 
         Height          =   315
         Left            =   645
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   6300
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
      Begin EMS.SmartTextBox txtPartSize 
         Height          =   315
         Left            =   4140
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   2460
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtWarehouse 
         Height          =   315
         Left            =   4140
         TabIndex        =   2
         Top             =   3180
         Width           =   4635
         _ExtentX        =   8176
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   4140
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   1380
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtPartCode 
         Height          =   315
         Left            =   4140
         TabIndex        =   1
         Top             =   1020
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   4140
         TabIndex        =   3
         Top             =   3540
         Width           =   4635
         _ExtentX        =   8176
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPTypeCode 
         Height          =   315
         Left            =   4140
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   1740
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   4140
         TabIndex        =   0
         Top             =   675
         Width           =   510
         _ExtentX        =   900
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   5040
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   675
         Width           =   3855
         _ExtentX        =   6800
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
      Begin EMS.SmartTextBox txtPTypeName 
         Height          =   315
         Left            =   4680
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   1740
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtUnitCode 
         Height          =   315
         Left            =   4140
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   2100
         Width           =   510
         _ExtentX        =   900
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtUnitName 
         Height          =   315
         Left            =   4680
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   2100
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   10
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
      Begin EMS.SmartTextBox txtPartModel 
         Height          =   315
         Left            =   4140
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   2820
         Width           =   4635
         _ExtentX        =   8176
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtUpper 
         Height          =   315
         Left            =   4140
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   4260
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin EMS.SmartTextBox txtLower 
         Height          =   315
         Left            =   4140
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   3900
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin EMS.SmartTextBox txtBalForward 
         Height          =   315
         Left            =   4140
         TabIndex        =   5
         Top             =   4980
         Visible         =   0   'False
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   999999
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
      Begin EMS.SmartTextBox txtTotStock 
         Height          =   315
         Left            =   6060
         TabIndex        =   6
         Top             =   4980
         Visible         =   0   'False
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   999999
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
      Begin MSMask.MaskEdBox dateData 
         Height          =   315
         Left            =   4140
         TabIndex        =   4
         Top             =   4620
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   5
         Left            =   3510
         TabIndex        =   52
         Top             =   735
         Width           =   585
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เคลื่อนไหวครั้งสุดท้าย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   11
         Left            =   2205
         TabIndex        =   51
         Top             =   4680
         Visible         =   0   'False
         Width           =   1830
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนคงเหลือ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   13
         Left            =   4980
         TabIndex        =   50
         Top             =   5010
         Visible         =   0   'False
         Width           =   1035
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ยอดยกมา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   12
         Left            =   3345
         TabIndex        =   49
         Top             =   5040
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนขั้นสูง"
         Height          =   195
         Index           =   10
         Left            =   3165
         TabIndex        =   48
         Top             =   4320
         Width           =   870
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนขั้นต่ำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   9
         Left            =   3150
         TabIndex        =   47
         Top             =   3960
         Width           =   885
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   195
         Index           =   6
         Left            =   3825
         TabIndex        =   46
         Top             =   2880
         Width           =   210
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3525
         TabIndex        =   45
         Top             =   1440
         Width           =   510
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   14
         Left            =   3570
         TabIndex        =   44
         Top             =   4680
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสหน่วยนับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   3105
         TabIndex        =   43
         Top             =   2160
         Width           =   930
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   2880
         TabIndex        =   42
         Top             =   1800
         Width           =   1155
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   3075
         TabIndex        =   29
         Top             =   1080
         Width           =   960
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ที่เก็บ"
         Height          =   195
         Index           =   7
         Left            =   3645
         TabIndex        =   41
         Top             =   3240
         Width           =   390
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาดพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   3330
         TabIndex        =   40
         Top             =   2520
         Width           =   705
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Index           =   8
         Left            =   3360
         TabIndex        =   39
         Top             =   3600
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Index           =   17
         Left            =   5600
         TabIndex        =   38
         Top             =   6360
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Index           =   18
         Left            =   8700
         TabIndex        =   37
         Top             =   6360
         Width           =   885
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   16
         Left            =   3000
         TabIndex        =   36
         Top             =   6360
         Width           =   645
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Index           =   15
         Left            =   120
         TabIndex        =   35
         Top             =   6360
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS608"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULENAME = "frmEMSS608"
Private Const FORM_TITLE = "ข้อมูลทะเบียนพัสดุ"
Private Const SCREEN_ID = "EMSS608"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Private m_colClsInventory As Collection
Private m_colClsInventoryOld As Collection
Private m_colClsPart As Collection

Private mPartID As String
Private mPartCode As String
Private mPartName As String
Private mPartTypeID As String
Private mPartTypeCode As String
Private mPartTypeName As String
Private mUnitID As String
Private mUnitCode As String
Private mUnitName As String
Private mMakeID As String
Private mMakeCode As String
Private mMakeName As String
Private mPartSize As String
Private mPartModel As String
Private mSTATUS As String

Private lost_focus_makecode As String
Private lost_focus_partcode As String
Private lost_focus_makename As String

Private m_strMakeID As String

Private OldMakeId As String
Private OldMakeCode As String
Private OldPartId As String
Private OldPartCode As String
Private OldWarehouse As String
Private OldRemark As String

Private OldChkStatus As Long

Private Const MODULE_NAME As String = "frmEMSS608"

Private mOld_make_no As String
Private mOld_part_no As String

'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Let Mode(pData As Enum_ScrMode)
   iMode = pData
End Property

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   iModeOld = iMode
   iMode = Add
   lost_focus_makecode = ""
   lost_focus_partcode = ""
   Set m_colClsInventoryOld = m_colClsInventory
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SetButton_Detail("PreAdd")
   Call ClearField
   
   mLock.UnlockUI
   If cmdSearch1.Enabled And cmdSearch1.Visible Then
      cmdSearch1.SetFocus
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If iMode = Add Then
      Call ClearMake
      Call ClearField
      Call ClearOld
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      GoTo BEFORE_EXIT
   End If

   Call MyCancelClick
   Call GetOld
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyCancelClick()
On Error GoTo ErrHandle
   iMode = iModeOld
     
   
   Set m_colClsInventory = Nothing
   Set m_colClsInventory = New Collection
   
   Set m_colClsInventory = m_colClsInventoryOld
   If m_colClsInventory Is Nothing Then
      iMode = Initial
      GoTo BEFORE_EXIT
   Else
      If Not m_colClsInventory.count > 0 Then
         iMode = Initial
         Set m_colClsInventory = Nothing
         Set m_colClsInventoryOld = Nothing
         Call ClearMake
         Call ClearData
         Call ClearField
         GoTo BEFORE_EXIT
      Else
         iMode = Ready
      End If
   End If


''      Call LoadAll
''      If Not GetData Then
''         GoTo BEFORE_EXIT
''      End If
''      Call LoadAll
   
   
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCancelClick")
   Err.Raise gErrhandler.LastErrNo, "MyCancelClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(dateData)
   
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
   If Not MyDeleteClick Then
      GoTo BEFORE_EXIT
   End If
   Call ClearData
   Call ClearField
   
   mOld_make_no = ""
   mOld_part_no = ""
   
   iMode = Initial
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
   MyDeleteClick = False
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not DeleteData Then
         GoTo BEFORE_EXIT
      End If
   Else
      GoTo BEFORE_EXIT
   End If
   MyDeleteClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Call SaveOld

   iModeOld = iMode
   iMode = edit
   Set m_colClsInventoryOld = m_colClsInventory
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle

   OldMakeId = mMakeID
   OldMakeCode = Trim$(txtMakeCode.Text)
   OldPartId = mPartID
   OldPartCode = txtPartCode.Text
   OldWarehouse = Trim$(txtWarehouse.Text)
   OldRemark = Trim$(txtRemark.Text)
   OldChkStatus = chkStatus.value

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub
Private Sub GetOld()
On Error GoTo ErrHandle

   txtMakeCode.Text = OldMakeCode
   mMakeID = OldMakeId
   txtPartCode.Text = OldPartCode
   mPartID = OldPartId
   txtWarehouse.Text = OldWarehouse
   txtRemark.Text = OldRemark
   chkStatus.value = OldChkStatus

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "GetOld")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub ClearOld()
On Error GoTo ErrHandle

   OldMakeCode = ""
   OldMakeId = ""
   OldPartCode = ""
   OldPartId = ""
   OldWarehouse = ""
   OldRemark = ""
   OldChkStatus = 1

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearOld")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub




Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Me.Hide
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
        
   If Not MySaveClick Then
      GoTo BEFORE_EXIT
   End If
   
   If iMode <> Add Then
      iMode = Ready
   Else
      Call ClearField
      Call ClearOld
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
   MySaveClick = False
   Set m_colClsInventoryOld = m_colClsInventory
   If iMode <> edit Then
      Set m_colClsInventory = Nothing
      Set m_colClsInventory = New Collection
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   Select Case iMode
      Case Add
         If Not AddData Then
            Set m_colClsInventory = m_colClsInventoryOld
            GoTo BEFORE_EXIT
         End If
      Case edit
         If Not EditData Then
            Set m_colClsInventory = m_colClsInventoryOld
            GoTo BEFORE_EXIT
         End If
         iMode = Ready
   End Select
   Set m_colClsInventoryOld = m_colClsInventory
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MySeachClick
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

Private Sub MySeachClick()
On Error GoTo ErrHandle
   iModeOld = iMode
   iMode = Ready
   Screen.MousePointer = vbHourglass
   frmEMSS632.lMAKE_CODE = Trim$(txtMakeCode.Text)
   'frmEMSS632.lSERVICE_OPTION = "Y"
   frmEMSS632.ModeOld = iModeOld
   frmEMSS632.Show vbModal, Me
   If frmEMSS632.Choose Then
      Call ClearMake
      
      txtMakeCode.Text = frmEMSS632.gMAKE_CODE
      mMakeID = frmEMSS632.gMAKE_ID
      txtMakeName.Text = frmEMSS632.gMAKE_NAME
      txtPartCode.Text = frmEMSS632.gPART_CODE
      mPartID = frmEMSS632.gPART_ID
      txtPartName.Text = frmEMSS632.gPART_NAME
      txtPTypeCode.Text = frmEMSS632.gPART_TYPE_CODE
      txtPTypeName.Text = frmEMSS632.gPART_TYPE_NAME
      txtUnitCode.Text = frmEMSS632.gUNIT_CODE
      txtUnitName.Text = frmEMSS632.gUNIT_SHORT_NAME
      txtPartSize.Text = frmEMSS632.gPART_SIZE
      txtPartModel.Text = frmEMSS632.gPART_MODEL
      txtWarehouse.Text = frmEMSS632.gWAREHOUSE
      txtRemark.Text = frmEMSS632.gREMARK
      txtLower.Text = Format_Number_EX(frmEMSS632.gLOWER_LIMIT)
      txtUpper.Text = Format_Number_EX(frmEMSS632.gUPPER_LIMIT)
      dateData.Text = ThaiDate(frmEMSS632.gLAST_JOURNAL)
      txtBalForward.Text = frmEMSS632.gBAL_FORWARD
      txtBalForward.Text = Format_Number(Trim$(txtBalForward.Text), 0, True)
      txtTotStock.Text = frmEMSS632.gTOT_STOCK
      txtTotStock.Text = Format_Number(Trim$(txtTotStock.Text), 0, True)
      If frmEMSS632.gStatus = "Y" Then
         chkStatus.value = 1
      Else
         chkStatus.value = 0
      End If
      txtUserCreate.Text = frmEMSS632.gCreate_user
      txtDateCreate.Text = BCDate(frmEMSS632.gCreate_datetime)
      txtUserModify.Text = frmEMSS632.gUpdate_user
      txtDateModify.Text = BCDate(frmEMSS632.gUpdate_datetime)
      
      
      'getdata[
      Set m_colClsInventory = frmEMSS632.ColClsInventory
      Call Unload(frmEMSS632)
      Set frmEMSS632 = Nothing
      ']
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      'Call LoadAll
      lost_focus_partcode = txtPartCode.Text
      lost_focus_makecode = txtMakeCode.Text
'      mLock.UnlockUI
'      If txtWarehouse.Enabled And txtWarehouse.Visible Then
'         txtWarehouse.SetFocus
'      End If
   Else
      iMode = frmEMSS632.ModeOld
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch1_Click()
On Error GoTo ErrHandle
Dim sPartId As String
Dim sMakeId As String

   Screen.MousePointer = vbHourglass
   frmEMSS635.lMAKE_CODE = Trim$(txtMakeCode.Text)
   frmEMSS635.lSTATUS = "Y"
   frmEMSS635.ModeOld = iModeOld
   frmEMSS635.FlagInsert = True
   frmEMSS635.Show vbModal, Me
   
   If frmEMSS635.Choose Then
      'getdata[
      
      Call SetButton_Detail("AfterPreAdd")
      
      'Call ClearMake
      txtMakeName.Text = ""
      mMakeID = ""
      txtMakeCode.Text = ""
      m_strMakeID = ""
      lost_focus_makecode = ""
      
      'Call ClearField
      Set m_colClsPart = frmEMSS635.ColClsPart
      mPartCode = m_colClsPart.Item(1).PartCode
      mPartName = m_colClsPart.Item(1).PartName
      mPartTypeID = CStr(m_colClsPart.Item(1).PartTypeID)
      mPartTypeCode = m_colClsPart.Item(1).PartTypeCode
      mPartTypeName = m_colClsPart.Item(1).PartTypeName
      mUnitID = CStr(m_colClsPart.Item(1).UnitID)
      mUnitCode = m_colClsPart.Item(1).UnitCode
      mUnitName = m_colClsPart.Item(1).UnitName
      mPartSize = m_colClsPart.Item(1).PartSize
      mPartModel = m_colClsPart.Item(1).PartModel
      mSTATUS = m_colClsPart.Item(1).Status
      sPartId = CStr(m_colClsPart.Item(1).PartID)
      sMakeId = CStr(m_colClsPart.Item(1).MakeID)
      m_strMakeID = CStr(m_colClsPart.Item(1).MakeID)
      mMakeCode = m_colClsPart.Item(1).MakeCode
      mMakeName = m_colClsPart.Item(1).MakeName
      
      txtPartCode.Text = mPartCode
      mPartID = sPartId
      lost_focus_partcode = txtPartCode.Text
      txtPartName.Text = mPartName
      
      txtPTypeCode.Text = mPartTypeCode
      txtPTypeName.Text = mPartTypeName
      
      txtUnitCode.Text = mUnitCode
      txtUnitName.Text = mUnitName
      txtPartSize.Text = mPartSize
      txtPartModel.Text = mPartModel
      
      txtMakeCode.Text = mMakeCode
      txtMakeName.Text = mMakeName
      
      txtPTypeCode.Text = mPartTypeCode
      txtPartModel.Text = mPartModel
      txtUnitCode.Text = mUnitCode
      txtMakeCode.Text = mMakeCode
      mMakeID = sMakeId
      lost_focus_makecode = txtMakeCode.Text
      
      txtMakeName.Text = mMakeName
      lost_focus_makename = txtMakeName.Text
            
      ']
   End If
   
   Call Unload(frmEMSS635)
   Set frmEMSS635 = Nothing


BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MySeachClick
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MyView2Click
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyView2Click()
On Error GoTo ErrHandle
   frmEMSS629.SCREENNO = SCREEN_ID
   frmEMSS629.Show vbModal
   'getdata[
   If frmEMSS629.Choose Then
      'If iMode <> Add Then
         Call ClearMake
      'End If
      m_strMakeID = frmEMSS629.MakeID
      mMakeID = frmEMSS629.MakeID
      txtMakeName.Text = frmEMSS629.MakeName
      txtMakeCode.Text = frmEMSS629.MakeCode
      lost_focus_makecode = txtMakeCode.Text
      lost_focus_makename = txtMakeName.Text
      mLock.UnlockUI
      If txtPartCode.Enabled And txtPartCode.Visible Then
         txtPartCode.SetFocus
      End If
   End If
  ']
   Call Unload(frmEMSS629)
   Set frmEMSS629 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyView4Click")
   Err.Raise gErrhandler.LastErrNo, "MyView4Click", gErrhandler.LastErrMsg
End Sub


Private Sub dateData_GotFocus()
On Error GoTo ErrHandle
   If Trim$(dateData.Text) <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(dateData)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dateData_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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
   Set m_colClsInventory = New Collection
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdSearch1.tag = "SEARCH1"
   cmdView1.tag = "SEARCH"
   cmdView2.tag = "SEARCH"
   
   lost_focus_makecode = ""
   lost_focus_partcode = ""
   
   mOld_make_no = ""
   mOld_part_no = ""
   
   iMode = Initial
   KeyPreview = True
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   Call InitForm_Style(Me, , True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_colClsInventory = Nothing
   Set m_colClsInventoryOld = Nothing
   Set frmEMSS608 = Nothing
   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtBalForward_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtBalForward.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtBalForward)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBalForward_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBalForward_LostFocus()
On Error GoTo ErrHandle
   If Not IsNumeric(Trim$(txtBalForward.Text)) Then
      Call MsgBox(GetMsg(Invalid_Data, lblData(12).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBalForward.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtBalForward.Text = Format_Number(Trim$(txtBalForward.Text), 0, True)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBalForward_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "txtBalForward_LostFocus", gErrhandler.LastErrMsg
End Sub

'-------------------------------------------------------------------------------------------------
'                                           TextBox_Event
'-------------------------------------------------------------------------------------------------
Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
Dim obj As Object
'   For Each obj In Me
'       If (TypeOf obj Is SmartTextBox) And (obj.Name <> "txtMakeCode") Then
'           obj.Text = ""
'       End If
'   Next obj
'   dateData.Text = "__/__/____"
'   Call ClearData
'   Call ClearMake
    
    
    If lost_focus_makecode <> "" Then
       
      mOld_make_no = ""
      
      If iMode <> Add Then
         lost_focus_makecode = ""
         mMakeID = ""
         txtMakeName.Text = ""
         Call ClearMake
         dateData.Text = "__/__/____"
         Call ClearData
         Call ClearField
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      ElseIf iMode = Add Then
         'If (Trim$(txtMakeName.Text) = lost_focus_makename) Then
            txtMakeName.Text = ""
            lost_focus_makename = ""
            lost_focus_makecode = ""
            txtMakeCode.Text = ""
            m_strMakeID = ""
            mMakeID = ""
            lost_focus_makecode = ""
            dateData.Text = "__/__/____"
            Call ClearData
            Call ClearField
         'End If
      End If
           
    End If
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtMakeCode.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMakeCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_GotFocus")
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

   If KeyAscii = 13 Then
   
      If Not CheckKeyPress_Permission(cmdView2.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
   
      If Trim$(txtMakeCode.Text) = "" Then
         Call ClearMake
         mLock.UnlockUI
         If txtMakeCode.Enabled And txtMakeCode.Visible Then
            txtMakeCode.SetFocus
         End If
         OldMakeCode = ""
         GoTo BEFORE_EXIT
      Else
            If Trim$(mOld_make_no) <> Trim$(txtMakeCode.Text) Then
                If Not GetMake() Then
                   Call ClearMake
                   mLock.UnlockUI
                   If txtMakeCode.Enabled And txtMakeCode.Visible Then
                      txtMakeCode.SetFocus
                   End If
                   mOld_make_no = ""
                   GoTo BEFORE_EXIT
                Else
                   lost_focus_makecode = txtMakeCode.Text
                   lost_focus_makename = txtMakeName.Text
                   mLock.UnlockUI
                   If txtPartCode.Enabled And txtPartCode.Visible Then
                      txtPartCode.SetFocus
                   End If
                   mOld_make_no = Trim$(txtMakeCode.Text)
                End If
            End If
      End If
   End If
   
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

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle
Dim obj As Object
Dim sTEMP As String
'   For Each obj In Me
'       If (TypeOf obj Is SmartTextBox) And (obj.Name <> "txtMakeCode") _
'         And (obj.Name <> "MakeName") And (obj.Name <> "PartCode") Then
'           obj.Text = ""
'       End If
'   Next obj
'   dateData.Text = "__/__/____"
'   Call ClearData

   
   mPartID = ""
   If lost_focus_partcode <> "" Then
      
      sTEMP = lost_focus_makecode
      lost_focus_makecode = ""
      mOld_part_no = ""
   
      If iMode <> Add Then
         
         
         lost_focus_partcode = ""
         dateData.Text = "__/__/____"
         Call ClearData
         
         If iMode = edit Then
            Call ClearField
         Else
            Call ClearField_Except_Make
         End If
         
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      
      ElseIf iMode = Add Then
         
         lost_focus_partcode = ""
         dateData.Text = "__/__/____"
         Call ClearData
         Call ClearField_Except_Make
         
      End If
      
      lost_focus_makecode = sTEMP
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtPartCode.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPartCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 Then
   
      If Not CheckKeyPress_Permission(cmdView2.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
   
'------------------------------------------------------------------------------------------------
'-----  Check Validation  -----  Check Validation  -----  Check Validation  -----  Check Validati
'------------------------------------------------------------------------------------------------
      If Trim$(txtMakeCode.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If mMakeID = "" Then
         Call MsgBox(GetMsg(No_Data_Match, lblData(5).Caption, "ไม่มีรายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
'-------------------------------------------------------------------------------------------------
      If Trim$(txtPartCode.Text) = "" Then
            iMode = Initial
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            Call ClearField
            Call ClearData
            mLock.UnlockUI
            If Not txtPartCode.Locked And txtPartCode.Visible Then
               txtPartCode.SetFocus
            End If
            GoTo BEFORE_EXIT
      Else
         
         If iMode = Add Then
               
               Call Get_Part
               iMode = Add
               Call SetMode(Me, iMode)
               Call SetButton(iMode)
               GoTo BEFORE_EXIT
            
         End If
            If Trim$(mOld_part_no) <> Trim$(txtPartCode.Text) Then
                     If Not GetData() Then
                        iMode = Initial
                        Call SetMode(Me, iMode)
                        Call SetButton(iMode)
                        Call ClearField_Except_Make
                        Call ClearData
                        mLock.UnlockUI
                        If Not txtPartCode.Locked And txtPartCode.Visible Then
                           txtPartCode.SetFocus
                        End If
                        mOld_part_no = ""
                        GoTo BEFORE_EXIT
                     Else
                        Call LoadAll
                        lost_focus_partcode = txtPartCode.Text
            '            mLock.UnlockUI
            '            If txtWarehouse.Enabled And txtWarehouse.Visible Then
            '               txtWarehouse.SetFocus
            '            End If
                        mOld_part_no = txtPartCode.Text
                        iMode = Ready
                        Call SetMode(Me, iMode)
                        Call SetButton(iMode)
                     End If
            End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearData()
On Error GoTo ErrHandle
   Set m_colClsInventory = Nothing
   Set m_colClsInventoryOld = Nothing
   lost_focus_makecode = ""
   lost_focus_partcode = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      dateData.Text = "__/__/____"
   Next obj
   lost_focus_makecode = ""
   mMakeID = ""
   lost_focus_partcode = ""
   mPartID = ""
   
'   mLock.UnlockUI
'   If txtMakeCode.Enabled And txtMakeCode.Visible Then
'      txtMakeCode.SetFocus
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_Except_Make()
On Error GoTo ErrHandle
Dim obj As control
Dim oldtxtMakeCode As String
Dim oldtxtMakeName As String
Dim oldlost_focus_makecode As String
   
   oldlost_focus_makecode = lost_focus_makecode
   lost_focus_makecode = ""
   oldtxtMakeCode = Trim$(txtMakeCode.Text)
   oldtxtMakeName = Trim$(txtMakeName.Text)
   
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      dateData.Text = "__/__/____"
   Next obj
      
   txtMakeCode.Text = oldtxtMakeCode
   txtMakeName.Text = oldtxtMakeName
   lost_focus_partcode = ""
   lost_focus_makecode = oldlost_focus_makecode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_Except_Make")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMake()
On Error GoTo ErrHandle
   txtMakeName.Text = ""
   txtMakeCode.Text = ""
   m_strMakeID = ""
   mMakeID = ""
   lost_focus_makecode = ""
   If Trim$(txtPartCode.Text) <> "" Then
      Call ClearField
      Call ClearData
      'If iMode <> Add Then
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      'End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMake")
   Err.Raise gErrhandler.LastErrNo, "ClearMake", gErrhandler.LastErrMsg
End Sub

Private Sub LoadAll()
On Error GoTo ErrHandle
   If m_colClsInventory Is Nothing Then
      GoTo BEFORE_EXIT
   Else
      If Not m_colClsInventory.count > 0 Then
         GoTo BEFORE_EXIT
      End If
   End If
   If m_colClsInventory.Item(1).MakeCode <> "" Then
      txtMakeCode.Text = m_colClsInventory.Item(1).MakeCode
   End If
   mMakeID = m_colClsInventory.Item(1).MakeID
   If m_colClsInventory.Item(1).MakeName <> "" Then
      txtMakeName.Text = m_colClsInventory.Item(1).MakeName
   End If
   txtPartCode.Text = m_colClsInventory.Item(1).PartCode
   mPartID = m_colClsInventory.Item(1).PartID
   txtPartName.Text = m_colClsInventory.Item(1).PartName
   txtPTypeCode.Text = m_colClsInventory.Item(1).PartTypeCode
   txtPTypeName.Text = m_colClsInventory.Item(1).PartTypeName
   txtUnitCode.Text = m_colClsInventory.Item(1).UnitCode
   txtUnitName.Text = m_colClsInventory.Item(1).UnitName
   txtPartSize.Text = m_colClsInventory.Item(1).PartSize
   txtPartModel.Text = m_colClsInventory.Item(1).PartModel
   txtWarehouse.Text = m_colClsInventory.Item(1).Warehouse
   txtRemark.Text = m_colClsInventory.Item(1).REMARK
   txtLower.Text = Format_Number_EX(m_colClsInventory.Item(1).Lower)
   txtUpper.Text = Format_Number_EX(m_colClsInventory.Item(1).Upper)
   dateData.Text = ThaiDate(m_colClsInventory.Item(1).LastJournal)
   'dateData.Text = BCDate(m_colClsInventory.Item(1).LastJournal)
   
   txtBalForward.Text = m_colClsInventory.Item(1).BalForward
   txtBalForward.Text = Format_Number(Trim$(txtBalForward.Text), 0, True)
   
   txtTotStock.Text = m_colClsInventory.Item(1).TotStock
   txtTotStock.Text = Format_Number(Trim$(txtTotStock.Text), 0, True)
   
   If m_colClsInventory.Item(1).Status = "Y" Then
      chkStatus.value = 1
   Else
      chkStatus.value = 0
   End If
   txtUserCreate.Text = m_colClsInventory.Item(1).CrUser
   txtDateCreate.Text = BCDate(m_colClsInventory.Item(1).CrDate)
   txtUserModify.Text = m_colClsInventory.Item(1).UUser
   txtDateModify.Text = BCDate(m_colClsInventory.Item(1).UDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAll")
   Err.Raise gErrhandler.LastErrNo, "LoadAll", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'CommandButton
                  
         'TextBox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtMakeCode.Locked = False
         txtPartCode.Locked = False
         'date
         dateData.Enabled = False
         cmdDate(0).Enabled = False
         chkStatus.Enabled = False
         txtPartCode.Enabled = True
         txtMakeCode.Enabled = True
         txtPartCode.Locked = False
         txtMakeCode.Locked = False
         cmdSearch1.Enabled = False
         cmdSearch1.Visible = False
         cmdView2.Enabled = cBoolTag(cmdView2.tag)
         cmdView1.Enabled = cBoolTag(cmdView1.tag)
         
      Case Add
         'CommandButton
         cmdView1.Enabled = False
         cmdSearch1.Visible = True
         'TextBox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
'         If Not txtMakeCode.Locked And txtMakeCode.Visible Then
'            txtMakeCode.SetFocus
'         End If
         'date
         dateData.Enabled = True
         chkStatus.Enabled = True
         chkStatus.value = 1
         cmdDate(0).Enabled = True
         chkStatus.Enabled = True
         txtPartCode.Enabled = True
         txtMakeCode.Enabled = True
         txtPartCode.Locked = True
         txtMakeCode.Locked = True
         cmdSearch1.Enabled = cBoolTag(cmdSearch1.tag)
         cmdSearch1.Visible = True
      Case edit
         'CommandButton
         cmdView1.Enabled = True
         cmdSearch1.Visible = False
         'TextBox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         txtMakeCode.Enabled = False
         txtPartCode.Enabled = False
'         If txtWarehouse.Locked And txtWarehouse.Visible Then
'            txtWarehouse.SetFocus
'         End If
         'date
         dateData.Enabled = True
         cmdDate(0).Enabled = True
         chkStatus.Enabled = True
         txtPartCode.Enabled = False
         txtMakeCode.Enabled = False
         cmdSearch1.Enabled = False
         cmdSearch1.Visible = False
      Case Ready
         'CommandButton
         
         'TextBox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtMakeCode.Locked = False
         txtPartCode.Locked = False
         'date
         dateData.Enabled = False
         cmdDate(0).Enabled = False
         chkStatus.Enabled = False
         txtPartCode.Enabled = True
         txtMakeCode.Enabled = True
         txtPartCode.Locked = False
         txtMakeCode.Locked = False
         cmdSearch1.Enabled = False
         cmdSearch1.Visible = False
         
'         cmdEdit.Enabled = cBoolTag(cmdEdit.Tag)
'         cmdDelete.Enabled = cBoolTag(cmdDelete.Tag)
'         cmdSearch.Enabled = cBoolTag(cmdSearch.Tag)
         cmdView1.Enabled = cBoolTag(cmdView1.tag)
         cmdView2.Enabled = cBoolTag(cmdView2.tag)
         
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim o_Inventory As clsInventory
   Set o_Inventory = New clsInventory
   ValidateData = False
'   If m_colClsInventoryOld Is Nothing Then
'   Call MsgBox(GetMsg(No_Data_Match, lblData(0).Caption, "ไม่มีรายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION)
'   GoTo BEFORE_EXIT
'   Else
'      If Not m_colClsInventoryOld.count > 0 Then
'         Call MsgBox(GetMsg(No_Data_Match, lblData(0).Caption, "ไม่มีรายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      End If
'   End If
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@

   If iMode = Add Then
      If Trim$(txtMakeCode.Text) = "" Then
         MsgBox "กรุณาเลือกรหัสพัสดุก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdSearch1.Enabled Then
            cmdSearch1.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtMakeCode.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMakeCode.Enabled And txtMakeCode.Visible Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPartCode.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPartCode.Enabled And txtPartCode.Visible Then
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Trim$(dateData.Text) = gConstMskDate Then
'      Call MsgBox(GetMsg(Missing_Data, lblData(11).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If dateData.Enabled And dateData.Visible Then
'         dateData.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
''   dateData.Enabled = True
''   If Trim$(dateData.Text) = gConstMskDate Then
''      Call MsgBox(GetMsg(Missing_Data, lblData(11).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
''      mLock.UnlockUI
''      dateData.SetFocus
''      GoTo BEFORE_EXIT
''   Else
''      If Not Validate_Date_MaskEd(dateData, lblData(11), True) Then
''         mLock.UnlockUI
''         dateData.Enabled = True
''         dateData.SetFocus
''         GoTo BEFORE_EXIT
''      End If
''   End If
   
   
   
''   If Trim$(txtBalForward.Text) = "" Then
''      Call MsgBox(GetMsg(Missing_Data, lblData(12).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
''      mLock.UnlockUI
''      If txtBalForward.Enabled And txtBalForward.Visible Then
''         txtBalForward.SetFocus
''      End If
''      GoTo BEFORE_EXIT
''   Else
''      If Not IsNumeric(Trim$(txtBalForward.Text)) Then
''         Call MsgBox(GetMsg(Invalid_Data, lblData(12).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
''         mLock.UnlockUI
''         If txtBalForward.Enabled And txtBalForward.Visible Then
''            txtBalForward.SetFocus
''         End If
''         GoTo BEFORE_EXIT
''         End If
''   End If
''   If Trim$(txtTotStock.Text) = "" Then
''      Call MsgBox(GetMsg(Missing_Data, lblData(13).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
''      mLock.UnlockUI
''      If txtTotStock.Enabled And txtTotStock.Visible Then
''         txtTotStock.SetFocus
''      End If
''      GoTo BEFORE_EXIT
''   Else
''      If Not IsNumeric(Trim$(txtTotStock.Text)) Then
''         Call MsgBox(GetMsg(Invalid_Data, lblData(13).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
''         mLock.UnlockUI
''         If txtTotStock.Enabled And txtTotStock.Visible Then
''            txtTotStock.SetFocus
''         End If
''         GoTo BEFORE_EXIT
''         End If
''   End If
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'   o_Inventory.InvID = m_colClsInventoryOld.Item(1).InvID
'   o_Inventory.PartID = m_colClsInInventory.Item(1).PartID
'   o_Inventory.Warehouse = m_colClsInventory.Item(1).Warehouse
'   o_Inventory.Lower = m_colClsInventory.Item(1).Lower
'   o_Inventory.Upper = m_colClsInventory.Item(1).Upper
'   o_Inventory.LastJournal = m_colClsInventory.Item(1).LastJournal
'   o_Inventory.BalForward = m_colClsInventory.Item(1).BalForward
'   o_Inventory.TotStock = m_colClsInventory.Item(1).TotStock
'   o_Inventory.Remark = m_colClsInventory.Item(1).Remark
'   o_Inventory.STATUS = m_colClsInventory.Item(1).STATUS
   
   'o_Inventory.InvID = m_colClsInventoryOld.Item(1).InvID
   
'   If mPartID = "" Then
'      o_Inventory.PartID = CStr(m_colClsInInventory.Item(1).PartID)
'   Else
'      o_Inventory.PartID = mPartID
'   End If
   
   o_Inventory.Warehouse = Trim$(txtWarehouse.Text)
   If Trim$(txtLower.Text) = "" Then
      o_Inventory.Lower = 0
   Else
      o_Inventory.Lower = CLng(Trim$(txtLower.Text))
   End If
   If Trim$(txtUpper.Text) = "" Then
      o_Inventory.Upper = 0
   Else
      o_Inventory.Upper = CLng(Trim$(txtUpper.Text))
   End If
   If dateData.Text <> gConstMskDate Then
      o_Inventory.LastJournal = DateDMY2YMD(dateData.Text)
   Else
      o_Inventory.LastJournal = ""
   End If
   o_Inventory.BalForward = CLng(Change_Data(Trim$(txtBalForward.Text)))
   o_Inventory.TotStock = CLng(Change_Data(Trim$(txtTotStock.Text)))
   o_Inventory.REMARK = Trim$(txtRemark.Text)
   If chkStatus.value = 0 Then
      o_Inventory.Status = "N"
   Else
      o_Inventory.Status = "Y"
   End If
   m_colClsInventory.Add o_Inventory
'------------------------------------------------------------------------------------------------
   ValidateData = True
BEFORE_EXIT:
   Set o_Inventory = Nothing
   Exit Function
ErrHandle:
   Set o_Inventory = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'################################################################################################
'#####  Call Service Function  #####  Call Service Function  #####  Call Service Function  ######
'################################################################################################
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sPID As String, sWare As String, sLower As String, sUpper As String
Dim sLastJournal As String, sBal As String, sTot As String, sMark As String, sStatus
Dim sData As String
   AddData = False

   If mPartID <> "" Then
      sPID = mPartID
   Else
      sPID = m_colClsInventory.Item(1).PartID
   End If
'   sWare = m_colClsInventory.Item(1).Warehouse
'   sLower = m_colClsInventory.Item(1).Lower
'   sUpper = m_colClsInventory.Item(1).Upper
'   sLastJournal = m_colClsInventory.Item(1).LastJournal
'   sBal = m_colClsInventory.Item(1).BalForward
'   sTot = m_colClsInventory.Item(1).TotStock
   sWare = Trim$(txtWarehouse.Text)
   sLower = Trim$(txtLower.Text)
   sUpper = Trim$(txtUpper.Text)
   sLastJournal = DateDMY2YMD(Change_Data(Trim$(dateData.Text)))
   sBal = Format_Number(Trim$(txtBalForward.Text), 0, False)
   sTot = Format_Number(Trim$(txtTotStock.Text), 0, False)
   sMark = Trim$(txtRemark.Text)
   If chkStatus.value = 0 Then
      sStatus = "N"
   Else
      sStatus = "Y"
   End If

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_ID", sPID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WAREHOUSE", sWare) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LOWER_LIMIT", sLower) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "UPPPER_LIMIT", sUpper) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LAST_JOURNAL", sLastJournal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BAL_FORWARD", sBal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOT_STOCK", sTot) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_InsInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_InsInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sID As String, sWare As String, sLower As String, sUpper As String
Dim sLastJournal As String, sBal As String, sTot As String, sMark As String, sStatus
Dim sData As String
   EditData = False
   sID = m_colClsInventory.Item(1).InvID
   sWare = Trim$(txtWarehouse.Text)
   sLower = m_colClsInventory.Item(1).Lower
   sUpper = m_colClsInventory.Item(1).Upper
   sLastJournal = DateDMY2YMD(dateData.Text)
   sBal = Format_Number(Trim$(txtBalForward.Text), 0, False)
   sTot = Format_Number(Trim$(txtTotStock.Text), 0, False)
   sMark = Trim$(txtRemark.Text)
   If chkStatus.value = 0 Then
      sStatus = "N"
   Else
      sStatus = "Y"
   End If
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INV_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WAREHOUSE", sWare) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LOWER_LIMIT", sLower) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "UPPER_LIMIT", sUpper) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LAST_JOURNAL", sLastJournal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BAL_FORWARD", sBal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOT_STOCK", sTot) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_UpdInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_UpdInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtUserModify.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   txtDateModify.Text = ThaiDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
      
   
   EditData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sID As String
Dim sData As String
   DeleteData = False
   sID = CStr(m_colClsInventory.Item(1).InvID)
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INV_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_DelInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_DelInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim rowCount As Long
Dim sData As String
Dim sPCode As String, sMID As String
Dim o_Inventory As clsInventory

   GetData = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sMID = mMakeID
   sPCode = txtPartCode.Text
   'input Data
   If Trim$(mPartID) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PART_ID", mPartID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", sMID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_GetInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   Set o_Inventory = New clsInventory
   Set m_colClsInventory = Nothing
   Set m_colClsInventory = New Collection
   o_Inventory.MakeID = mMakeID
   o_Inventory.MakeCode = gSASc.SASDGetValue(lngOutCode, "MAKE_CODE[0]")
   o_Inventory.MakeName = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")
   o_Inventory.InvID = gSASc.SASDGetValue(lngOutCode, "INV_ID[0]")
   o_Inventory.PartID = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   o_Inventory.PartCode = gSASc.SASDGetValue(lngOutCode, "PART_CODE[0]")
   o_Inventory.PartName = gSASc.SASDGetValue(lngOutCode, "PART_NAME[0]")
   o_Inventory.PartTypeID = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_ID[0]")
   o_Inventory.PartTypeCode = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   o_Inventory.PartTypeName = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   o_Inventory.UnitID = gSASc.SASDGetValue(lngOutCode, "UNIT_ID[0]")
   o_Inventory.UnitCode = gSASc.SASDGetValue(lngOutCode, "UNIT_CODE[0]")
   o_Inventory.UnitName = gSASc.SASDGetValue(lngOutCode, "UNIT_SHORT_NAME[0]")
   o_Inventory.PartSize = gSASc.SASDGetValue(lngOutCode, "PART_SIZE[0]")
   o_Inventory.PartModel = gSASc.SASDGetValue(lngOutCode, "PART_MODEL[0]")
   o_Inventory.Warehouse = gSASc.SASDGetValue(lngOutCode, "WAREHOUSE[0]")
   If gSASc.SASDGetValue(lngOutCode, "LOWER_LIMIT[0]") = "" Then
      o_Inventory.Lower = 0
   Else
      o_Inventory.Lower = gSASc.SASDGetValue(lngOutCode, "LOWER_LIMIT[0]")
   End If
   If gSASc.SASDGetValue(lngOutCode, "UPPER_LIMIT[0]") = "" Then
      o_Inventory.Upper = 0
   Else
      o_Inventory.Upper = gSASc.SASDGetValue(lngOutCode, "UPPER_LIMIT[0]")
   End If
   o_Inventory.LastJournal = gSASc.SASDGetValue(lngOutCode, "LAST_JOURNAL[0]")
   o_Inventory.BalForward = gSASc.SASDGetValue(lngOutCode, "BAL_FORWARD[0]")
   o_Inventory.TotStock = gSASc.SASDGetValue(lngOutCode, "TOT_STOCK[0]")
   o_Inventory.REMARK = gSASc.SASDGetValue(lngOutCode, "REMARK[0]")
   o_Inventory.Status = gSASc.SASDGetValue(lngOutCode, "STATUS[0]")
   o_Inventory.CrUser = gSASc.SASDGetValue(lngOutCode, "CREATE_USER[0]")
   o_Inventory.CrDate = gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]")
   o_Inventory.UUser = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER[0]")
   o_Inventory.UDate = gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]")
   Call m_colClsInventory.Add(o_Inventory)

   GetData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function GetMake() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetMake = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtMakeCode.Text)
   'input Data
   'If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", mMakeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sCode) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_GetMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   m_strMakeID = gSASc.SASDGetValue(lngOutCode, "MAKE_ID[0]")
   mMakeID = gSASc.SASDGetValue(lngOutCode, "MAKE_ID[0]")
   txtMakeName.Text = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")
   

   GetMake = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   Err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function


'
'
'
'Dim mavarData() As Variant
'Dim mRowCount As Long
'
'Private msGroupCode As String
'Private msGroupName As String
'Private m_UnitNo As String
'Private m_UnitName As String
'
'Private msPartCode As String
'Private msPartName As String
'Private msInventoryCode As String
'Private msInventoryName As String
'Private msStatus As String
'Private msMoney_type As String
'
'Private Sub cmdDate_Click(Index As Integer)
'
'   Call ClickCalendar(dateData(Index))
'
'End Sub
'
'Private Sub cmdExit_Click()
'
'   Me.Hide
'   Unload Me
'
'End Sub
'
'Private Sub cmdSearch_Click(Index As Integer)
'   Select Case Index
'      Case 0
'         frmEMSS632.Show vbModal
'      Case 1
'         frmEMSS635.Show vbModal
'   End Select
'
'End Sub
'
'Private Sub cmdView1_Click()
'
'   frmEMSS632.Show vbModal
'
'End Sub
'
'Private Sub cmdView2_Click()
'
'   frmEMSS628.Show vbModal
'
'End Sub
'
'Private Sub cmdView3_Click()
'
'   frmEMSS633.Show vbModal
'
'End Sub
'
'Private Sub cmdView4_Click()
'
'   frmEMSS632.Show vbModal
'
'End Sub
'
'Private Sub Form_Activate()
'
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = FORM_TITLE
'
'End Sub
'
'Private Sub Form_Load()
'
'   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
'   Call SetButton(Initial)
'
'End Sub
'
''Public Sub ShowData_group()
''
'''   msGroupCode = frmEMSS628.TypeNo
'''   msGroupName = frmEMSS628.TypeName
''
''   'ข้อมูลลง text
''   txtPTypeCode.Text = msGroupCode
''   txtPTypeName.Text = msGroupName
''
''End Sub
''
''Public Sub ShowData_unit()
''
''   m_UnitNo = frmEMSS633.UnitCode
''   m_UnitName = frmEMSS633.UnitName
''
''   'ข้อมูลลง text
''   txtUnitCode.Text = m_UnitNo
''   txtUnitName.Text = m_UnitName
''
''End Sub
'
''Public Sub ShowData_Inventory()
''
''   msInventoryCode = frmEMSS632.InventoryNo
''   msInventoryName = frmEMSS632.InventoryName
''
''   'ข้อมูลลง text
''   txtPartCode.Text = msInventoryCode
''   txtInventoryName.Text = msInventoryName
''
''End Sub
'
'Public Sub ShowData_part()
'
''   msPartCode = frmEMSS632.sPartCode
''   msPartName = frmEMSS632.sPartName
''   msInventoryCode = frmEMSS632.sInventoryCode
''   msStatus = frmEMSS632.sStatus
''   msMoney_type = frmEMSS632.sMoney_Type
'
'   If msPartCode = "" Then
'      Exit Sub
'   End If
'
'   'ข้อมูลลง text
'   txtPartCode.Text = msPartCode
'   txtPartName.Text = msPartName
'
'   'ข้อมูลลง text
'   txtPTypeCode.Text = "07"
'   txtPTypeName.Text = "อุปกรณ์ซ่อมบำรุง"
'   txtUnitCode.Text = "01 "
'   txtUnitName.Text = "ชิ้น"
'   txtPartSize.Text = "ใหญ่"
'   txtPartCode.Text = "255"
'   txtInventoryName.Text = "Samsung"
'   txtPartModel.Text = "SE 280"
'   txtWarehouse.Text = "คลังพัสดุ"
'   txtRemark.Text = "เพื่อใช้ซ่อมรถขุดตีนตะขาบ"
'   txtLower.Text = "10"
'   txtUpper.Text = "25"
'   chkStatus.Value = 1
'
'End Sub
'
'Public Sub ShowData_part1()
'
''   msPartCode = frmEMSS635.sPartCode
''   msPartName = frmEMSS635.sPartName
''   msInventoryCode = frmEMSS635.sInventoryCode
''   msStatus = frmEMSS635.sStatus
'
'   If msPartCode = "" Then
'      Exit Sub
'   End If
'
'   'ข้อมูลลง text
'   txtPartCode.Text = msPartCode
'   txtPartName.Text = msPartName
'
'   'ข้อมูลลง text
'   txtPTypeCode.Text = "07"
'   txtPTypeName.Text = "อุปกรณ์ซ่อมบำรุง"
'   txtUnitCode.Text = "01 "
'   txtUnitName.Text = "ชิ้น"
'   txtPartSize.Text = "ใหญ่"
'   txtPartCode.Text = "255"
'   txtInventoryName.Text = "Samsung"
'   txtPartModel.Text = "SE 280"
'   txtRemark.Text = "เพื่อใช้ซ่อมรถขุดตีนตะขาบ"
'
'End Sub
'
'Private Sub cmdAdd_Click()
'
'   Call SetButton(Add)
'
'End Sub
'
'Private Sub cmdCancel_Click()
'
'   Call SetButton(Initial)
'
'End Sub
'
'Private Sub cmdEdit_Click()
'
'   Call SetButton(Edit)
'
'End Sub
'
'Private Sub cmdSave_Click()
'
'   Call SetButton(Add)
'   ClearField
'
'End Sub
'
'Private Sub SetButton(p_iActMode As Enum_ScrMode)
'On Error GoTo ErrHandle
'Dim obj As control
'    Select Case p_iActMode
'        Case Initial
''            For Each obj In Me
''                If (TypeOf obj Is TextBox) Or (TypeOf obj Is Label) Or (TypeOf obj Is ComboBox) Then
''                    obj.Enabled = False
''                End If
''            Next
'            cmdView.Enabled = True
'            cmdSearch(1).Enabled = False
'
'            cmdAdd.Enabled = True
'            cmdEdit.Enabled = True
'            cmdDelete.Enabled = True
'            cmdSave.Enabled = True
'            cmdCancel.Enabled = True
'
'            cmdView.Visible = True
'
'            cmdAdd.Visible = True
'            cmdEdit.Visible = True
'            cmdDelete.Visible = True
'            cmdSearch(0).Visible = True
'            cmdSearch(1).Visible = False
'            cmdPrint.Visible = False
'            cmdCancel.Visible = False
'            cmdSave.Visible = False
'            cmdExit.Visible = True
'            ClearField
'
'        Case Add
''            For Each obj In Me
''                If (TypeOf obj Is TextBox) Or (TypeOf obj Is Label) Or (TypeOf obj Is ComboBox) Then
''                    obj.Enabled = True
''                End If
''            Next
'            cmdView.Enabled = False
'            cmdSearch(1).Enabled = True
'
'            cmdAdd.Enabled = False
'            cmdEdit.Enabled = False
'            cmdDelete.Enabled = False
'            cmdSave.Enabled = True
'            cmdCancel.Enabled = True
'
'            cmdAdd.Visible = True
'            cmdEdit.Visible = False
'            cmdDelete.Visible = False
'            cmdSearch(0).Visible = False
'            cmdSearch(1).Visible = True
'            cmdPrint.Visible = False
'            cmdCancel.Visible = True
'            cmdSave.Visible = True
'            cmdExit.Visible = False
'
'            ClearField
'
'        Case Edit
''            For Each obj In Me
''                If (TypeOf obj Is TextBox) Or (TypeOf obj Is Label) Then
''                    obj.Enabled = True
''                End If
''            Next
'            cmdAdd.Enabled = False
'            cmdEdit.Enabled = False
'            cmdDelete.Enabled = False
'            cmdSave.Enabled = True
'            cmdCancel.Enabled = True
'
'            cmdAdd.Visible = False
'            cmdEdit.Visible = True
'            cmdDelete.Visible = False
'            cmdSearch(0).Visible = False
'            cmdSearch(1).Visible = False
'            cmdPrint.Visible = False
'            cmdCancel.Visible = True
'            cmdSave.Visible = True
'            cmdExit.Visible = False
'
'        Case Else
'            MsgBox "NO CASE"
'
'   End Select
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
''   Call gErrhandler.LogError(MODULEName, "cmdClose_Click")
''   MsgBox gErrhandler.LastErrMsg
''   If Not gErrhandler.WriteErrorStackTrace() Then
''      MsgBox gErrhandler.ErrorStack
''   End If
'End Sub
'
'Private Sub ClearField()
'Dim obj As control
'
'   For Each obj In Me
'       If (TypeOf obj Is SmartTextBox) Then
'           obj.Text = ""
'       End If
'   Next
'
'   Exit Sub
'
'End Sub
'
'

Private Function Change_DATETIME_TO_DATE(strTemp As String) As String
On Error GoTo ErrHandle

Dim i As Long
   
   i = InStr(1, strTemp, " ")
   If i <= 0 Then
      Change_DATETIME_TO_DATE = gConstMskDate
      Exit Function
   End If
   
   Change_DATETIME_TO_DATE = Trim$(Mid$(strTemp, 1, i - 1))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_DATETIME_TO_DATE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtRemark.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtRemark)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtTotStock_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtTotStock.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtTotStock)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTotStock_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTotStock_LostFocus()
On Error GoTo ErrHandle
   If Not IsNumeric(Trim$(txtTotStock.Text)) Then
      Call MsgBox(GetMsg(Invalid_Data, lblData(13).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtTotStock.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtTotStock.Text = Format_Number(Trim$(txtTotStock.Text), 0, True)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTotStock_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "txtTotStock_LostFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtWarehouse_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtWarehouse.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtWarehouse)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtWarehouse_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton_Detail(pMode As String)
On Error GoTo ErrHandle
Dim obj As control
   Select Case pMode
      Case "PreAdd"
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         
         cmdView2.Enabled = False
         cmdDate(0).Enabled = False
         chkStatus.Enabled = False
      Case "AfterPreAdd"
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         
         cmdView2.Enabled = False
         cmdDate(0).Enabled = True
         chkStatus.Enabled = True
         
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_Detail")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Function Change_Data(strTemp As String) As String
On Error GoTo ErrHandle
   
   If Trim$(strTemp) = "" Then
      Change_Data = "0"
   ElseIf Trim$(strTemp) = gConstMskDate Then
      Change_Data = CONST_INITIAL_DATE
   Else
      Change_Data = strTemp
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_Data")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Get_Part() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sPCode As String, sMCode As String
Dim sOutput As String
Dim sTEMP As String

   Get_Part = False
   
   If (Trim$(txtPartCode.Text) = "" Or m_strMakeID = "") Then
      GoTo BEFORE_EXIT
   End If
   
   sPCode = txtPartCode.Text
   sMCode = m_strMakeID

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Trim$(mPartID) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PART_ID", mPartID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", sMCode) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_GetPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   
   'm_strPartID = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   sTEMP = lost_focus_makecode
   lost_focus_makecode = ""
   lost_focus_partcode = ""
   txtPartCode.Text = gSASc.SASDGetValue(lngOutCode, "PART_CODE[0]")
   lost_focus_partcode = txtPartCode.Text
   mPartID = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   
   txtPartName.Text = gSASc.SASDGetValue(lngOutCode, "PART_NAME[0]")
   'm_strPartTypeID = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_ID[0]")
      
   txtPTypeCode.Text = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   txtPTypeName.Text = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   
   'm_strUnitID = gSASc.SASDGetValue(lngOutCode, "UNIT_ID[0]")
   txtUnitCode.Text = gSASc.SASDGetValue(lngOutCode, "UNIT_CODE[0]")
  
   txtUnitName.Text = gSASc.SASDGetValue(lngOutCode, "UNIT_SHORT_NAME[0]")
   txtPartSize.Text = gSASc.SASDGetValue(lngOutCode, "PART_SIZE[0]")
  
   'm_strMakeCode = txtMakeCode.Text
   'm_strMakeName = txtMakeName.Text

   txtPartModel.Text = gSASc.SASDGetValue(lngOutCode, "PART_MODEL[0]")
   'txtRemark.Text = gSASc.SASDGetValue(lngOutCode, "REMARK[0]")
   
   lost_focus_makecode = sTEMP
   Get_Part = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Part")
   Err.Raise gErrhandler.LastErrNo, "Get_Part", gErrhandler.LastErrMsg
End Function

Private Function Format_Number_EX(strTemp As String) As String
On Error GoTo ErrHandle

   If Trim$(strTemp) = "" Then
      Format_Number_EX = ""
   Else
      If InStr(strTemp, ",") > 0 Then
         Format_Number_EX = strTemp
      Else
         Format_Number_EX = Format_Number(strTemp, 0, True)
      End If
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Number_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
