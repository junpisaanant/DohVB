VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS108_n 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7470
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11955
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7470
   ScaleWidth      =   11955
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelSend 
      Caption         =   "ยกเลิกส่งส่วนกลาง"
      Height          =   375
      Left            =   5520
      TabIndex        =   54
      Top             =   7020
      Width           =   1455
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "ส่งส่วนกลาง"
      Height          =   375
      Left            =   5520
      TabIndex        =   52
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   6
      Top             =   7020
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   1
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   3
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame fraTransaction 
      BackColor       =   &H00FFFFFF&
      Height          =   6645
      Left            =   0
      TabIndex        =   9
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkNotAppr 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่อนุมัติ"
         Height          =   285
         Left            =   3120
         TabIndex        =   55
         Top             =   3120
         Width           =   1095
      End
      Begin EMS.ComboSelect cboExpName 
         Height          =   315
         Index           =   1
         Left            =   2070
         TabIndex        =   51
         Top             =   1905
         Width           =   5000
         _ExtentX        =   8811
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
      Begin EMS.ComboSelect cboExpName 
         Height          =   315
         Index           =   0
         Left            =   2070
         TabIndex        =   50
         Top             =   1530
         Width           =   5000
         _ExtentX        =   8811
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
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Index           =   2
         Left            =   3255
         Style           =   1  'Graphical
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   3915
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Index           =   1
         Left            =   7245
         Style           =   1  'Graphical
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   3540
         Width           =   375
      End
      Begin VB.CheckBox chkAppr 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อนุมัติ"
         Height          =   285
         Left            =   2085
         TabIndex        =   41
         Top             =   3120
         Width           =   855
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2835
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   435
         Width           =   375
      End
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         Left            =   2085
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   800
         Width           =   1215
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Index           =   0
         Left            =   3255
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1170
         Width           =   375
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   795
         Left            =   2085
         TabIndex        =   19
         Top             =   4305
         Width           =   9015
         _ExtentX        =   15901
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MultiLine       =   -1  'True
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
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   525
         Left            =   120
         TabIndex        =   10
         Top             =   6030
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   100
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
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   100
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
            Left            =   6360
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   100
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
            Left            =   9500
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   100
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
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5600
            TabIndex        =   18
            Top             =   160
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8500
            TabIndex        =   17
            Top             =   160
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2700
            TabIndex        =   16
            Top             =   160
            Width           =   735
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   160
            Width           =   555
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   2085
         TabIndex        =   25
         Top             =   1170
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtTransferAmt 
         Height          =   315
         Left            =   2085
         TabIndex        =   26
         Top             =   2280
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtBFAmt 
         Height          =   315
         Index           =   0
         Left            =   7275
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   1530
         Width           =   1815
         _ExtentX        =   3201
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
      Begin EMS.SmartTextBox txtBFAmt 
         Height          =   315
         Index           =   1
         Left            =   7275
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   1905
         Width           =   1815
         _ExtentX        =   3201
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
      Begin EMS.SmartTextBox txtCfAmt 
         Height          =   315
         Index           =   0
         Left            =   9315
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   1530
         Width           =   1695
         _ExtentX        =   2990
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
      Begin EMS.SmartTextBox txtCfAmt 
         Height          =   315
         Index           =   1
         Left            =   9315
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   1905
         Width           =   1695
         _ExtentX        =   2990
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3255
         TabIndex        =   31
         Top             =   435
         Width           =   4650
         _ExtentX        =   8202
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   2085
         TabIndex        =   32
         Top             =   435
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2085
         TabIndex        =   44
         Top             =   3540
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
         Index           =   1
         Left            =   6075
         TabIndex        =   45
         Top             =   3540
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   2085
         TabIndex        =   46
         Top             =   3915
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtApprAmt 
         Height          =   315
         Left            =   6075
         TabIndex        =   57
         Top             =   3915
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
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
      Begin VB.Label lblApprAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4695
         TabIndex        =   59
         Top             =   3975
         Width           =   1290
      End
      Begin VB.Label lblCurrency 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   7965
         TabIndex        =   58
         Top             =   3975
         Width           =   375
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   4040
         TabIndex        =   56
         Top             =   2340
         Width           =   375
      End
      Begin VB.Label lblStage 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ขั้นตอน : "
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   9120
         TabIndex        =   53
         Top             =   495
         Width           =   2175
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   5505
         TabIndex        =   49
         Top             =   3600
         Width           =   480
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสารขออนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   510
         TabIndex        =   48
         Top             =   3600
         Width           =   1485
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ได้รับอนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   870
         TabIndex        =   47
         Top             =   3975
         Width           =   1125
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1305
         TabIndex        =   40
         Top             =   495
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วงเงินคงเหลือหลังถัวจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9315
         TabIndex        =   39
         Top             =   1230
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วงเงินคงเหลือก่อนถัวจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7275
         TabIndex        =   38
         Top             =   1230
         Width           =   1815
      End
      Begin VB.Label lblExp 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็นรายการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1155
         TabIndex        =   37
         Top             =   1960
         Width           =   840
      End
      Begin VB.Label lblExp 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จากรายการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1185
         TabIndex        =   36
         Top             =   1590
         Width           =   810
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1125
         TabIndex        =   35
         Top             =   860
         Width           =   870
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1305
         TabIndex        =   34
         Top             =   1230
         Width           =   690
      End
      Begin VB.Label lblTransferAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1230
         TabIndex        =   33
         Top             =   2340
         Width           =   765
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1320
         TabIndex        =   20
         Top             =   4305
         Width           =   675
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   8
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelAppr 
      Caption         =   "ยกเลิกถัวจ่าย"
      Height          =   375
      Left            =   7380
      TabIndex        =   21
      Top             =   7020
      Width           =   1335
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   9000
      TabIndex        =   5
      Top             =   7020
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   7
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprTrans 
      Caption         =   "อนุมัติการถัวจ่าย"
      Height          =   375
      Left            =   7380
      TabIndex        =   4
      Top             =   6600
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS108_n"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS108"
Private Const SCREEN_ID = "ACCS108"
Private Const TITLE_NAME = "ถัวจ่ายเงินงบประมาณ"

Public Event UnloadForm()

Private iMode As Enum_ScrMode

Private mCOrg As clsOrg
Private mDocStage As String
Private mCenterAppr As String
Private mTransferID As String
Private CurrentBudgetYear As String
Private mDocOrgCenter As String

Private mClsExpense As clsExpense

'--------------------------- FUNCTION --------------------------------
Public Function SetReadyToApprove(pTransferID As String) As Boolean
On Error GoTo ErrHandle
   SetReadyToApprove = False

   mTransferID = pTransferID
   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   chkAppr.value = 1
   chkAppr.value = 0
   

   iMode = accept
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   SetReadyToApprove = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetReadyToApprove")
   Err.Raise gErrhandler.LastErrNo, "SetReadyToApprove", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   chkAppr.Enabled = False
   lblApprAmt.ForeColor = CONST_TEXT_BLACK
   
    If mCenterAppr = "Y" And mDocOrgCenter = "N" Then
        chkNotAppr.Visible = True
        chkNotAppr.Enabled = False
        lblApprAmt.Visible = True
        txtApprAmt.Visible = True
        txtApprAmt.Enabled = False
        lblCurrency.Visible = True
    Else
        chkNotAppr.Visible = False
        chkNotAppr.Enabled = False
        lblApprAmt.Visible = False
        txtApprAmt.Visible = False
        txtApprAmt.Enabled = False
        lblCurrency.Visible = False
    End If

   Select Case ScrMode
      Case Initial, Ready
         mskOrgCode.Enabled = False: lblOrg.ForeColor = CONST_TEXT_BLACK
         cmdFindOrg.Enabled = False
         cboBudgetYear.Enabled = False: lblBudgetYear.ForeColor = CONST_TEXT_BLACK
         mskDate(0).Enabled = False: cmdCalen(0).Enabled = False: lblDate(0).ForeColor = CONST_TEXT_BLACK
         
         cboExpName(0).Enabled = False: lblExp(0).ForeColor = CONST_TEXT_BLACK
         cboExpName(1).Enabled = False: lblExp(1).ForeColor = CONST_TEXT_BLACK
         
         txtTransferAmt.Enabled = False: lblTransferAmt.ForeColor = CONST_TEXT_BLACK
         
         txtDocNo.Enabled = False: lblDocNo.ForeColor = CONST_TEXT_BLACK
         
         mskDate(1).Enabled = False: cmdCalen(1).Enabled = False: lblDate(1).ForeColor = CONST_TEXT_BLACK
         mskDate(2).Enabled = False: cmdCalen(2).Enabled = False: lblDate(2).ForeColor = CONST_TEXT_BLACK
         
         txtRemark.Enabled = False
         
         
         Select Case ScrMode
            Case Initial
               cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
               cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
               cmdConfirm.Visible = False: cmdConfirm.Enabled = False
               cmdSend.Visible = False: cmdSend.Enabled = False
               cmdCancelSend.Visible = False: cmdCancelSend.Enabled = False
               lblStage.Visible = False
            
            Case Ready
               lblStage.Visible = True
               Select Case mDocStage
                  Case "D"    'ร่าง
                     cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
                     cmdConfirm.Visible = False: cmdConfirm.Enabled = False
                     cmdCancelSend.Visible = False: cmdCancelSend.Enabled = False
               
                     If mCenterAppr = "Y" And gUser.ORG_CENTER = "N" Then
                        cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
                        cmdSend.Visible = True: cmdSend.Enabled = cBoolTag(cmdSend.tag)
                     ElseIf mCenterAppr = "Y" And gUser.ORG_CENTER = "Y" And (gUser.ORG_ID <> mCOrg.ORG_ID) Then
                        cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
                        cmdSend.Visible = False: cmdSend.Enabled = False
                        cmdEdit.Enabled = False
                        cmdDelete.Enabled = False
                     Else
                        cmdApprTrans.Visible = True: cmdApprTrans.Enabled = cBoolTag(cmdApprTrans.tag)
                        cmdSend.Visible = False: cmdSend.Enabled = False
                     End If
                     
                  Case "A", "C"   'อนุมัติ / ไม่อนุมัติ
                     If mCenterAppr = "Y" And gUser.ORG_CENTER = "N" Then
                        cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
                     Else
                        cmdCancelAppr.Visible = True: cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
                     End If
                     cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
                     cmdConfirm.Visible = False: cmdConfirm.Enabled = False
                     cmdSend.Visible = False: cmdSend.Enabled = False
                     cmdCancelSend.Visible = False: cmdCancelSend.Enabled = False
                     cmdEdit.Enabled = False
                     cmdDelete.Enabled = False
               
               Case "S"   'ส่งส่วนกลาง
                     cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
                     cmdConfirm.Visible = False: cmdConfirm.Enabled = False
                     cmdSend.Visible = False: cmdSend.Enabled = False
                     
                    If mCenterAppr = "Y" And gUser.ORG_CENTER = "N" Then
                        cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
                        cmdCancelSend.Visible = True: cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag)
                    Else
                        cmdApprTrans.Visible = True: cmdApprTrans.Enabled = cBoolTag(cmdApprTrans.tag)
                        cmdCancelSend.Visible = False: cmdCancelSend.Enabled = False
                    End If
                     
                     cmdEdit.Enabled = False
                     cmdDelete.Enabled = False
                        
               End Select
         End Select
            
      Case Add
         If gUser.IsOrgCenter Then
            mskOrgCode.Enabled = True
            cmdFindOrg.Enabled = True
         Else
            mskOrgCode.Enabled = False
            cmdFindOrg.Enabled = False
         End If
         lblOrg.ForeColor = CONST_TEXT_BLUE
         lblStage.Visible = False
         
         cboBudgetYear.Enabled = True: lblBudgetYear.ForeColor = CONST_TEXT_BLUE
         mskDate(0).Enabled = True: cmdCalen(0).Enabled = True: lblDate(0).ForeColor = CONST_TEXT_BLUE
                  
         cboExpName(0).Enabled = True: lblExp(0).ForeColor = CONST_TEXT_BLUE
         cboExpName(1).Enabled = True: lblExp(1).ForeColor = CONST_TEXT_BLUE
         
         txtTransferAmt.Enabled = True: lblTransferAmt.ForeColor = CONST_TEXT_BLUE
         
         txtDocNo.Enabled = False: lblDocNo.ForeColor = CONST_TEXT_BLACK
         
         mskDate(1).Enabled = False: cmdCalen(1).Enabled = False: lblDate(1).ForeColor = CONST_TEXT_BLACK
         mskDate(2).Enabled = False: cmdCalen(2).Enabled = False: lblDate(2).ForeColor = CONST_TEXT_BLACK
         
         txtRemark.Enabled = False
      
         cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
         cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
         cmdConfirm.Visible = False: cmdConfirm.Enabled = False
         cmdSend.Visible = False: cmdSend.Enabled = False
         cmdCancelSend.Visible = False: cmdCancelSend.Enabled = False
         
         mLock.UnlockUI
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         Else
            If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
               cboBudgetYear.SetFocus
            End If
         End If
      
      Case edit
         lblStage.Visible = False
         Select Case mDocStage
            Case "D"
               If gUser.IsOrgCenter Then
                  mskOrgCode.Enabled = True
                  cmdFindOrg.Enabled = True
               Else
                  mskOrgCode.Enabled = False
                  cmdFindOrg.Enabled = False
               End If
               
               lblOrg.ForeColor = CONST_TEXT_BLUE
               
               cboBudgetYear.Enabled = True: lblBudgetYear.ForeColor = CONST_TEXT_BLUE
               mskDate(0).Enabled = True: cmdCalen(0).Enabled = True: lblDate(0).ForeColor = CONST_TEXT_BLUE
               
               cboExpName(0).Enabled = True: lblExp(0).ForeColor = CONST_TEXT_BLUE
               cboExpName(1).Enabled = True: lblExp(1).ForeColor = CONST_TEXT_BLUE
               
               txtTransferAmt.Enabled = True: lblTransferAmt.ForeColor = CONST_TEXT_BLUE
               
               txtDocNo.Enabled = False: lblDocNo.ForeColor = CONST_TEXT_BLACK
               txtRemark.Enabled = False
               mskDate(1).Enabled = False: cmdCalen(1).Enabled = False: lblDate(1).ForeColor = CONST_TEXT_BLACK
               mskDate(2).Enabled = False: cmdCalen(2).Enabled = False: lblDate(2).ForeColor = CONST_TEXT_BLACK
         
            Case "A"
               mskOrgCode.Enabled = False: lblOrg.ForeColor = CONST_TEXT_BLACK: cmdFindOrg.Enabled = False
               cboBudgetYear.Enabled = False: lblBudgetYear.ForeColor = CONST_TEXT_BLACK
               mskDate(0).Enabled = False: cmdCalen(0).Enabled = False: lblDate(0).ForeColor = CONST_TEXT_BLACK
               
               cboExpName(0).Enabled = False: lblExp(0).ForeColor = CONST_TEXT_BLACK
               cboExpName(1).Enabled = False: lblExp(1).ForeColor = CONST_TEXT_BLACK
               
               txtTransferAmt.Enabled = False: lblTransferAmt.ForeColor = CONST_TEXT_BLACK
               
               If mCenterAppr = "Y" And gUser.ORG_CENTER = "N" Then
                    txtDocNo.Enabled = False: lblDocNo.ForeColor = CONST_TEXT_BLACK
                    mskDate(1).Enabled = False: cmdCalen(1).Enabled = False: lblDate(1).ForeColor = CONST_TEXT_BLACK
                    mskDate(2).Enabled = False: cmdCalen(2).Enabled = False: lblDate(2).ForeColor = CONST_TEXT_BLACK
               Else
                    txtDocNo.Enabled = True: lblDocNo.ForeColor = CONST_TEXT_BLUE
                    mskDate(1).Enabled = True: cmdCalen(1).Enabled = True: lblDate(1).ForeColor = CONST_TEXT_BLUE
                    mskDate(2).Enabled = True: cmdCalen(2).Enabled = True: lblDate(2).ForeColor = CONST_TEXT_BLUE
               End If
               
               txtRemark.Enabled = True
               
         End Select
                           
         cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
         cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
         cmdConfirm.Visible = False: cmdConfirm.Enabled = False
         cmdSend.Visible = False: cmdSend.Enabled = False
         cmdCancelSend.Visible = False: cmdCancelSend.Enabled = False
         
         mLock.UnlockUI
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         ElseIf cboBudgetYear.Visible And cboBudgetYear.Enabled Then
            cboBudgetYear.SetFocus
         ElseIf txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
      
      Case accept 'ยืนยัน
         lblStage.Visible = True
         mskOrgCode.Enabled = False: lblOrg.ForeColor = CONST_TEXT_BLACK: cmdFindOrg.Enabled = False
         cboBudgetYear.Enabled = False: lblBudgetYear.ForeColor = CONST_TEXT_BLACK
         mskDate(0).Enabled = False: cmdCalen(0).Enabled = False: lblDate(0).ForeColor = CONST_TEXT_BLACK
         
         cboExpName(0).Enabled = False: lblExp(0).ForeColor = CONST_TEXT_BLACK
         cboExpName(1).Enabled = False: lblExp(1).ForeColor = CONST_TEXT_BLACK
         
         txtTransferAmt.Enabled = False: lblTransferAmt.ForeColor = CONST_TEXT_BLACK
         
         txtDocNo.Enabled = True: lblDocNo.ForeColor = CONST_TEXT_BLUE
         
         mskDate(1).Enabled = True: cmdCalen(1).Enabled = True: lblDate(1).ForeColor = CONST_TEXT_BLUE
         mskDate(2).Enabled = True: cmdCalen(2).Enabled = True: lblDate(2).ForeColor = CONST_TEXT_BLUE
         
         txtRemark.Enabled = True
         
         cmdAdd.Visible = False: cmdAdd.Enabled = False
         cmdEdit.Visible = False: cmdEdit.Enabled = False
         cmdDelete.Visible = False: cmdDelete.Enabled = False
         cmdSearch.Visible = False: cmdSearch.Enabled = False
         cmdSave.Visible = False: cmdSave.Enabled = False
         cmdExit.Visible = False: cmdExit.Enabled = False
         cmdCancel.Visible = True: cmdCancel.Enabled = True
         
         cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
         cmdApprTrans.Visible = True: cmdApprTrans.Enabled = False
         cmdSend.Visible = False: cmdSend.Enabled = False
         cmdCancelSend.Visible = False: cmdCancelSend.Enabled = False
         
         If mCenterAppr = "Y" And gUser.ORG_CENTER = "N" Then
            cmdConfirm.Visible = False: cmdConfirm.Enabled = False
         Else
            cmdConfirm.Visible = True: cmdConfirm.Enabled = True
         End If
         
         If mCenterAppr = "Y" And mDocOrgCenter = "N" Then
            chkAppr.Enabled = True
            chkAppr.value = 0
            chkNotAppr.Enabled = True
            chkNotAppr.value = 0
            txtApprAmt.Enabled = True
         Else
            chkAppr.Enabled = False
            chkAppr.value = 1
            chkNotAppr.value = 0
            txtApprAmt.text = txtTransferAmt.text
         End If
                  
         mLock.UnlockUI
         If txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
         
   End Select

'   If (gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then
''      cmdDelete.Enabled = cBoolTag(cmdDelete.Tag)
''      cmdEdit.Enabled = cBoolTag(cmdEdit.Tag)
'   Else
'      cmdDelete.Enabled = False
'      cmdEdit.Enabled = False
'      cmdApprTrans.Enabled = False
'      cmdCancelAppr.Enabled = False
'      cmdCancelSend.Enabled = False
'      cmdSend.Enabled = False
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdFindOrg, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetCtrlProperty(cboBudgetYear, i)
   
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdCalen(0), i)
   
   Call SetCtrlProperty(cboExpName(0), i)
   Call SetSmartTextBoxProperty(txtBFAmt(0), i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtCfAmt(0), i, True, eCurrency)
   
   Call SetCtrlProperty(cboExpName(1), i)
   Call SetSmartTextBoxProperty(txtBFAmt(1), i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtCfAmt(1), i, True, eCurrency)
   
   Call SetSmartTextBoxProperty(txtTransferAmt, i, , eCurrency)
   
   Call SetCtrlProperty(chkAppr, i)
   Call SetCtrlProperty(chkNotAppr, i)
   Call SetSmartTextBoxProperty(txtDocNo, i, , , 100)
   
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdCalen(1), i)
   
   Call SetCtrlProperty(mskDate(2), i)
   Call SetCtrlProperty(cmdCalen(2), i)
   Call SetSmartTextBoxProperty(txtApprAmt, i, , eCurrency)
   
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   
   Call SetCtrlProperty(cmdSend, i)
   Call SetCtrlProperty(cmdCancelSend, i)
   Call SetCtrlProperty(cmdApprTrans, i)
   Call SetCtrlProperty(cmdCancelAppr, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdConfirm, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
   
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.text = gUser.Org_Name
   
   cmdCancelAppr.Top = cmdApprTrans.Top
   cmdConfirm.Top = cmdSave.Top
   cmdCancel.Top = cmdExit.Top
   cmdCancelSend.Top = cmdSend.Top
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub PrepairData(Optional OrgChange As Boolean = True)
On Error GoTo ErrHandle

   If OrgChange Then
      Set mCOrg = New clsOrg
      
      mskOrgCode.tag = ""
      txtOrgName.text = ""
      If Not GetOrg_Acc(mCOrg, mskOrgCode, IIf(gUser.IsOrgCenter, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then
         mLock.UnlockUI
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      txtOrgName.text = mCOrg.Org_Name
      cboBudgetYear.Clear
      
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, IIf(mCOrg.ORG_CENTER = FLAG_Y, B_CENTER_BUDGET, B_BRANCH_BUDGET), mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
      
   End If

   cboExpName(0).Clear
   cboExpName(1).Clear
   txtBFAmt(0).text = "": txtCfAmt(0).text = ""
   txtBFAmt(1).text = "": txtCfAmt(1).text = ""

   Set mClsExpense = New clsExpense
   cboExpName(0).Clear: cboExpName(1).Clear
   
   Set mClsExpense = New clsExpense
   If Not mClsExpense.init(mCOrg.ORG_ID, cboBudgetYear.text, Exp_Use, CStr(IIf(mCOrg.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT
   If Not mClsExpense.LoadData_CboExpenseName(cboExpName(0), False) Then GoTo BEFORE_EXIT
   If Not mClsExpense.LoadData_CboExpenseName(cboExpName(1), False) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrepairData")
   Err.Raise gErrhandler.LastErrNo, "PrepairData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDraft()
On Error GoTo ErrHandle

   mTransferID = ""
   mCenterAppr = ""

   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.text = gUser.Org_Name
   
   cboBudgetYear.Clear
   
   mskDate(0).text = gConstMskDate
   
   cboExpName(0).Clear: txtBFAmt(0).text = "": txtCfAmt(0).text = ""
   cboExpName(1).Clear: txtBFAmt(1).text = "": txtCfAmt(1).text = ""
   
   txtTransferAmt.text = ""
   
   txtRemark.text = ""
   
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDraft")
   Err.Raise gErrhandler.LastErrNo, "ClearDraft", gErrhandler.LastErrMsg
End Sub

Private Sub ClearApprove()
On Error GoTo ErrHandle

   chkAppr.value = 0
   chkNotAppr.value = 0
   txtDocNo.text = ""
   txtApprAmt.text = ""
   txtRemark.text = ""
   mskDate(1).text = gConstMskDate
   mskDate(2).text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearApprove")
   Err.Raise gErrhandler.LastErrNo, "ClearApprove", gErrhandler.LastErrMsg
End Sub

'--------------------------- TRANSACTION FUNCTION --------------------------

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim tmpDate As String

   sServiceName = "A1_GetTransferMoney"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   mTransferID = SASDGetValue(gSaSc, lngSout, "TRANSFER_ID")
   mCOrg.ORG_ID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mCOrg.ORG_FULLCODE = SASDGetValue(gSaSc, lngSout, "ORG_CODE")
   mskOrgCode.text = Format_OrgAddress(mCOrg.ORG_FULLCODE)
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   mCOrg.Org_Name = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   txtOrgName.text = mCOrg.Org_Name
   
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, IIf(mCOrg.ORG_CENTER = FLAG_Y, B_CENTER_BUDGET, B_BRANCH_BUDGET), mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   cboBudgetYear.text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   
   mskDate(0).text = ThaiDate(SASDGetValue(gSaSc, lngSout, "TRANSFER_DATE"))
      
   Set mClsExpense = New clsExpense
   If Not mClsExpense.init(mCOrg.ORG_ID, cboBudgetYear.text, Exp_Use, CStr(IIf(mCOrg.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT
   If Not mClsExpense.LoadData_CboExpenseName(cboExpName(0), False) Then GoTo BEFORE_EXIT
   If Not mClsExpense.LoadData_CboExpenseName(cboExpName(1), False) Then GoTo BEFORE_EXIT
      
   cboExpName(0).text = SASDGetValue(gSaSc, lngSout, "FR_EXP_NAME")
   cboExpName(1).text = SASDGetValue(gSaSc, lngSout, "TO_EXP_NAME")
   
   mCenterAppr = SASDGetValue(gSaSc, lngSout, "CENTER_APPR")
   mDocStage = SASDGetValue(gSaSc, lngSout, "STAGE")
   If mDocStage = CONST_STAGE_DRAFT_DOCUMENT Then
      lblStage.Caption = "ขั้นตอน : " & CONST_TEXT_DOC_STAGE_D
   ElseIf mDocStage = CONST_STAGE_APPROVE_DOCUMENT Then
       lblStage.Caption = "ขั้นตอน : " & CONST_TEXT_DOC_STAGE_A & "ถัวจ่าย"
   ElseIf mDocStage = CONST_STAGE_SENT_TO_CENTER Then
        lblStage.Caption = "ขั้นตอน : " & CONST_TEXT_DOC_STAGE_S
   ElseIf mDocStage = CONST_STAGE_NOT_APPR_DOC Then
        lblStage.Caption = "ขั้นตอน : " & CONST_TEXT_DOC_STAGE_C & "ให้ถัวจ่าย"
   End If
   
   If mDocStage = "A" Then
        chkAppr.value = 1
        chkNotAppr.value = 0
   ElseIf mDocStage = "C" Then
        chkAppr.value = 0
        chkNotAppr.value = 1
   Else
        chkAppr.value = 0
        chkNotAppr.value = 0
   End If
   
   
   txtTransferAmt.text = SASDGetValue(gSaSc, lngSout, "TRANSFER_AMT")
   txtApprAmt.text = SASDGetValue(gSaSc, lngSout, "APPR_AMT")
   
   txtBFAmt(0).text = SASDGetValue(gSaSc, lngSout, "FROM_BF_AMT")
   txtBFAmt(1).text = SASDGetValue(gSaSc, lngSout, "TO_BF_AMT")
   
   txtCfAmt(0).text = SASDGetValue(gSaSc, lngSout, "FROM_CF_AMT")
   txtCfAmt(0).text = SASDGetValue(gSaSc, lngSout, "TO_CF_AMT")
   
   mDocOrgCenter = SASDGetValue(gSaSc, lngSout, "DOC_ORG_CENTER")
   
   OnTransferAmtChange
   
   tmpDate = SASDGetValue(gSaSc, lngSout, "APPR_DATE")
   mskDate(1).text = IIf(tmpDate = "", gConstMskDate, ThaiDate(tmpDate))
   
   tmpDate = SASDGetValue(gSaSc, lngSout, "APPR_DOC_DATE")
   mskDate(2).text = IIf(tmpDate = "", gConstMskDate, ThaiDate(tmpDate))
   
   txtDocNo.text = SASDGetValue(gSaSc, lngSout, "APPR_DOC_NO")
   txtRemark.text = SASDGetValue(gSaSc, lngSout, "REMARK")
   
   txtCreateUser.text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sFromExpID As String, sToExpID As String
Dim mStage As String

   sFromExpID = cboExpName(0).tag
   sToExpID = cboExpName(1).tag
   
   If chkAppr.value = 1 Then
        mStage = "A"
   ElseIf chkNotAppr.value = 1 Then
        mStage = "C"
   Else
        mStage = "D"
   End If
'   mStage = IIf(chkAppr.value = 1, "A", "D")

   sServiceName = "A1_InsTransferMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_DATE", DateDMY2YMD(mskDate(0).text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "FROM_EXP_ID", sFromExpID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_EXP_ID", sToExpID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_AMT", UnFormat_Number(txtTransferAmt.text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", mStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_BF_AMT", UnFormat_Number(txtBFAmt(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CF_AMT", UnFormat_Number(txtCfAmt(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_BF_AMT", UnFormat_Number(txtBFAmt(1).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_CF_AMT", UnFormat_Number(txtCfAmt(1).text)) Then GoTo BEFORE_EXIT
   
   If Not mskDate(2).text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", DateDMY2YMD(mskDate(2).text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not txtDocNo.text = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not mskDate(1).text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_DATE", DateDMY2YMD(mskDate(1).text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not txtRemark.text = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mTransferID = SASDGetValue(gSaSc, lngSout, "TRANSFER_ID")

InsertData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sFromExpID As String, sToExpID As String
Dim mStage As String

   sFromExpID = cboExpName(0).tag
   sToExpID = cboExpName(1).tag
   mStage = IIf(chkAppr.value = 1, "A", "D")

   sServiceName = "A1_UpdTransferMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_DATE", DateDMY2YMD(mskDate(0).text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "FROM_EXP_ID", sFromExpID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_EXP_ID", sToExpID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_AMT", UnFormat_Number(txtTransferAmt.text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", mStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_BF_AMT", UnFormat_Number(txtBFAmt(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CF_AMT", UnFormat_Number(txtCfAmt(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_BF_AMT", UnFormat_Number(txtBFAmt(1).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_CF_AMT", UnFormat_Number(txtCfAmt(1).text)) Then GoTo BEFORE_EXIT
   
   If Not mskDate(2).text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", DateDMY2YMD(mskDate(2).text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not txtDocNo.text = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not mskDate(1).text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_DATE", DateDMY2YMD(mskDate(1).text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not txtRemark.text = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

UpdateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

   sServiceName = "A1_DelTransferMoney"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function ApproveData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sStage As String
Dim sApprAmt As String

   sServiceName = "A1_ApprTransferMoney"
   If chkAppr.value = 1 Then
        sStage = "A"
        sApprAmt = UnFormat_Number(Trim$(txtApprAmt.text))
   ElseIf chkNotAppr.value = 1 Then
        sStage = "C"
        sApprAmt = "0"
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_AMT", sApprAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LOGIN_ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", DateDMY2YMD(mskDate(1).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_DATE", DateDMY2YMD(mskDate(2).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Save(gSaSc, lngSout) Then GoTo BEFORE_EXIT

ApproveData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ApproveData")
   Err.Raise gErrhandler.LastErrNo, "ApproveData", gErrhandler.LastErrMsg
End Function

Private Function CancelApprData() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String
Dim sStage As String

   sServiceName = "A1_ApprTransferMoney"
   sStage = "D"
    
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LOGIN_ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not Trim$(txtRemark.text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Save(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   CancelApprData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprData")
   Err.Raise gErrhandler.LastErrNo, "CancelApprData", gErrhandler.LastErrMsg
End Function

Private Function SendCenter(stage As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

   SendCenter = False
   
   sServiceName = "A1_ApprTransferMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", stage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LOGIN_ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
      
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Save(gSaSc, lngSout) Then GoTo BEFORE_EXIT

SendCenter = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ApproveData")
   Err.Raise gErrhandler.LastErrNo, "ApproveData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim strTmp As String
   
   strTmp = mskOrgCode.tag
   mskOrgCode.tag = ""
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, "หน่วยงาน", True, mCOrg, IIf(gUser.IsOrgCenter, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf strTmp <> mskOrgCode.tag Then
      Call PrepairData
   End If
   
   If cboBudgetYear.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_InBudgetYear(mskDate(0).text, cboBudgetYear.text, lblDate(0).Caption, True) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboExpName(0).text = "" Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblExp(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(0).Visible And cboExpName(0).Enabled Then
         cboExpName(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      cboExpName(0).tag = mClsExpense.EXP_ID(cboExpName(0).value)
   End If
   
   If cboExpName(1).text = "" Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblExp(1).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(1).Visible And cboExpName(1).Enabled Then
         cboExpName(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      cboExpName(1).tag = mClsExpense.EXP_ID(cboExpName(1).value)
   End If
   
   If cboExpName(0).tag = cboExpName(1).tag Then
      Call GetResMsg(0, "ไม่สามารถเลือกรายการค่าใช้จ่ายซ้ำได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(1).Visible And cboExpName(1).Enabled Then
         cboExpName(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtTransferAmt.text, lblTransferAmt.Caption, True, True) Then
      mLock.UnlockUI
      If txtTransferAmt.Visible And txtTransferAmt.Enabled Then
         txtTransferAmt.SetFocus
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

Private Function ValidateApprove() As Boolean
On Error GoTo ErrHandle

   If chkAppr.value = 0 And chkNotAppr.value = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อนุมัติ หรือ ไม่อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If chkAppr.Visible And chkAppr.Enabled Then
         chkAppr.SetFocus
      End If
      GoTo BEFORE_EXIT
    End If
   
   If Trim$(txtDocNo.text) = "" And chkAppr.value = 1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(1).text, lblDate(1).Caption, IIf(chkAppr.value = 1, True, False), IIf(chkAppr.value = 1, True, False)) Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf (mskDate(1).text <> gConstMskDate And mskDate(0).text <> gConstMskDate) Then
      If Not AccValidate_Date_Compare(mskDate(1).text, mskDate(0).text, lblDate(1).Caption, lblDate(0).Caption, DATECMP_LESSER) Then
        mLock.UnlockUI
        If mskDate(1).Visible And mskDate(1).Enabled Then
           mskDate(1).SetFocus
        End If
        GoTo BEFORE_EXIT
      End If
   End If

   If Not AccValidate_Date(mskDate(2).text, lblDate(2).Caption, IIf(chkAppr.value = 1, True, False), IIf(chkAppr.value = 1, True, False)) Then
      mLock.UnlockUI
      If mskDate(2).Visible And mskDate(2).Enabled Then
         mskDate(2).SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf (mskDate(1).text <> gConstMskDate And mskDate(2).text <> gConstMskDate) Then
      If Not AccValidate_Date_Compare(mskDate(2).text, mskDate(1).text, lblDate(2).Caption, lblDate(1).Caption, DATECMP_LESSER) Then
        mLock.UnlockUI
        If mskDate(2).Visible And mskDate(2).Enabled Then
           mskDate(2).SetFocus
        End If
        GoTo BEFORE_EXIT
      End If
   ElseIf (mskDate(0).text <> gConstMskDate And mskDate(2).text <> gConstMskDate) Then
      If Not AccValidate_Date_Compare(mskDate(2).text, mskDate(0).text, lblDate(2).Caption, lblDate(0).Caption, DATECMP_LESSER) Then
        mLock.UnlockUI
        If mskDate(2).Visible And mskDate(2).Enabled Then
           mskDate(2).SetFocus
        End If
        GoTo BEFORE_EXIT
      End If
   End If
     
   If Not AccValidate_Number(txtApprAmt.text, lblApprAmt.Caption, IIf(mCenterAppr = "Y" And chkAppr.value = 1, True, False), IIf(mCenterAppr = "Y" And chkAppr.value = 1, True, False)) Then
      mLock.UnlockUI
      If txtApprAmt.Visible And txtApprAmt.Enabled Then
         txtApprAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   

ValidateApprove = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprove")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprove", gErrhandler.LastErrMsg
End Function

Private Sub OnExpenseChange(Index As Integer)
On Error GoTo ErrHandle

   If cboExpName(Index).listindex < 0 Then
      txtBFAmt(Index).text = ""
      txtCfAmt(Index).text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtBFAmt(Index).text = mClsExpense.EXP_AVAIL_AMT(cboExpName(Index).value)
   OnTransferAmtChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnExpenseChange")
   Err.Raise gErrhandler.LastErrNo, "OnExpenseChange", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call PrepairData(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call PrepairData(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExpName_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   OnExpenseChange Index
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExpName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExpName_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   OnExpenseChange Index

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExpName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> accept Then GoTo BEFORE_EXIT
   
   If chkAppr.value = 1 Then
        chkNotAppr.value = 0
        lblDocNo.ForeColor = CONST_TEXT_BLUE
        lblDate(1).ForeColor = CONST_TEXT_BLUE
        lblDate(2).ForeColor = CONST_TEXT_BLUE
        lblApprAmt.ForeColor = CONST_TEXT_BLUE
        txtApprAmt.Enabled = IIf(mCenterAppr = "Y", True, False)
   Else
        lblDocNo.ForeColor = CONST_TEXT_BLACK
        lblDate(1).ForeColor = CONST_TEXT_BLACK
        lblDate(2).ForeColor = CONST_TEXT_BLACK
        lblApprAmt.ForeColor = CONST_TEXT_BLACK
    End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkNotAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> accept Then GoTo BEFORE_EXIT
   
   If chkNotAppr.value = 1 Then
        chkAppr.value = 0
        lblDocNo.ForeColor = CONST_TEXT_BLACK
        lblDate(1).ForeColor = CONST_TEXT_BLACK
        lblDate(2).ForeColor = CONST_TEXT_BLACK
        lblApprAmt.ForeColor = CONST_TEXT_BLACK
        txtApprAmt.Enabled = False
    End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkNotAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'----------------------------------- CONTORL EVENT -----------------------------------

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, , IIf(gUser.ORG_CENTER = FLAG_Y, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then GoTo BEFORE_EXIT
   
   Call PrepairData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการส่งส่วนกลางหรือไม่", _
             vbYesNo + vbQuestion + vbDefaultButton2, _
             MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SendCenter("S") Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSend_Click")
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
   
   If MsgBox("ต้องการยกเลิกส่งส่วนกลางหรือไม่", _
             vbYesNo + vbQuestion + vbDefaultButton2, _
             MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SendCenter("X") Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   mskOrgCode.tag = ""
   txtOrgName.text = ""
   
   cboBudgetYear.Clear
   cboExpName(0).Clear
   cboExpName(1).Clear
   
   txtBFAmt(0).text = "": txtCfAmt(0).text = ""
   txtBFAmt(1).text = "": txtCfAmt(1).text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT

   Call PrepairData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnTransferAmtChange()
On Error GoTo ErrHandle
    Dim sTransferAmt As String

    If mDocStage = "A" Or mDocStage = "C" Or (iMode = accept And chkAppr.value = 1) Then
        sTransferAmt = UnFormat_Number(txtApprAmt.text)
    Else
        sTransferAmt = UnFormat_Number(txtTransferAmt.text)
    End If

   If Len(cboExpName(0).text) > 0 Then
      txtCfAmt(0).text = val(UnFormat_Number(txtBFAmt(0).text)) - val(sTransferAmt)
   End If
   
   If Len(cboExpName(1).text) > 0 Then
      txtCfAmt(1).text = val(UnFormat_Number(txtBFAmt(1).text)) + val(sTransferAmt)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnTransferAmtChange")
   Err.Raise gErrhandler.LastErrNo, "OnTransferAmtChange", gErrhandler.LastErrMsg
End Sub

Private Sub txtApprAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   OnTransferAmtChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtApprAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTransferAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   OnTransferAmtChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTransferAmt_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

' ----------------------------- FORM EVENT -------------------------------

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
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCOrg = New clsOrg
   Set mClsExpense = New clsExpense
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdApprTrans.tag = "APPROVE"
   cmdCancelAppr.tag = "C_APPROVE"
   cmdSend.tag = "SEND"
   cmdCancelSend.tag = "C_SEND"
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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

'Private Sub Form_Unload(Cancel As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set mCOrg = Nothing
'   Set mClsExpense = Nothing
'   Set mLock = Nothing
'   Set frmACCS108_n = Nothing
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCOrg = Nothing
   Set mClsExpense = Nothing
   Set mLock = Nothing
   Set frmACCS108_n = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------- MAIN BUTTON -------------------------------------

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearDraft
   ClearApprove
   
   Call PrepairData
   
   iMode = Add
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)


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

Private Sub cmdApprTrans_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   chkAppr.value = 1
   chkNotAppr.value = 0

   iMode = accept
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprTrans_Click")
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
   
   Select Case iMode
      Case Add
         iMode = Initial
         Call ClearDraft
         Call ClearApprove
      Case edit
         If GetData Then
            iMode = Ready
         End If
      Case accept
         iMode = Ready
         Call ClearApprove
   End Select

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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

Private Sub cmdCancelAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการยกเลิกอนุมัติถัวจ่ายหรือไม่", _
             vbYesNo + vbQuestion + vbDefaultButton2, _
             MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not CancelApprData Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelAppr_Click")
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
   
   If Not ValidateApprove Then GoTo BEFORE_EXIT
   If Not ApproveData Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sDetail = "ขออนุมัติ จากงบ " & cboExpName(0).text & _
             " ถัวจ่ายให้ " & cboExpName(1).text & _
             " จำนวนเงิน " & Format_Money(Trim$(UnFormat_Number(txtTransferAmt.text))) & " บาท "

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), _
             vbYesNo + vbQuestion + vbDefaultButton2, _
             MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearDraft
   Call ClearApprove
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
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
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   Select Case iMode
      Case Add
         If Not InsertData Then GoTo BEFORE_EXIT
      Case edit
         If Not UpdateData Then GoTo BEFORE_EXIT
   End Select
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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
Dim frmSrh As frmACCS108s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmSrh = New frmACCS108s
   Load frmSrh
   
   frmSrh.Show vbModal
   If frmSrh.P_SELECTED Then
   
      iMode = Initial
      
      ClearDraft
      ClearApprove
      
      mTransferID = frmSrh.P_TRANSFER_ID
      If GetData Then
         iMode = Ready
      End If
   
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   Unload frmSrh
   Set frmSrh = Nothing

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
