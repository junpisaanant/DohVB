VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS108 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7065
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11955
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7065
   ScaleWidth      =   11955
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   6
      Top             =   6600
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
      BackColor       =   &H00C0E0FF&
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
         TabIndex        =   52
         Top             =   3120
         Width           =   1095
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Index           =   1
         Left            =   3255
         Style           =   1  'Graphical
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   3910
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Index           =   2
         Left            =   7125
         Style           =   1  'Graphical
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   3540
         Width           =   375
      End
      Begin VB.CheckBox chkAppr 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อนุมัติ"
         Height          =   285
         Left            =   2085
         TabIndex        =   43
         Top             =   3120
         Width           =   855
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Left            =   2835
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   435
         Width           =   375
      End
      Begin VB.ComboBox cboExpName 
         Height          =   315
         Index           =   1
         Left            =   2085
         TabIndex        =   25
         Top             =   1900
         Width           =   4365
      End
      Begin VB.ComboBox cboExpName 
         Height          =   315
         Index           =   0
         Left            =   2085
         TabIndex        =   24
         Top             =   1530
         Width           =   4365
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
         Width           =   8325
         _ExtentX        =   14684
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
         Height          =   495
         Left            =   120
         TabIndex        =   10
         Top             =   6060
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   80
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
            Top             =   80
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
            Left            =   6400
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   80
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
            Left            =   9520
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   80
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
            Height          =   255
            Left            =   5660
            TabIndex        =   18
            Top             =   110
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   17
            Top             =   110
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   16
            Top             =   110
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   15
            Top             =   110
            Width           =   555
         End
      End
      Begin MSMask.MaskEdBox mskTransferDate 
         Height          =   315
         Left            =   2085
         TabIndex        =   27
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
         TabIndex        =   28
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
      Begin EMS.SmartTextBox txtBFAmtFR 
         Height          =   315
         Left            =   6675
         TabIndex        =   29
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
      Begin EMS.SmartTextBox txtBFAmtTO 
         Height          =   315
         Left            =   6675
         TabIndex        =   30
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
      Begin EMS.SmartTextBox txtCfAmtFR 
         Height          =   315
         Left            =   8715
         TabIndex        =   31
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
      Begin EMS.SmartTextBox txtCfAmtTO 
         Height          =   315
         Left            =   8715
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1900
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
         TabIndex        =   33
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
         TabIndex        =   34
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
         TabIndex        =   46
         Top             =   3540
         Width           =   2895
         _ExtentX        =   5106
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
      Begin MSMask.MaskEdBox mskApprDocDate 
         Height          =   315
         Left            =   5955
         TabIndex        =   47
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
      Begin MSMask.MaskEdBox mskApprDate 
         Height          =   315
         Left            =   2085
         TabIndex        =   48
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
         Left            =   5955
         TabIndex        =   54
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
         Left            =   4530
         TabIndex        =   56
         Top             =   3975
         Width           =   1290
      End
      Begin VB.Label lblCurrency 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   7860
         TabIndex        =   55
         Top             =   3975
         Width           =   495
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   4035
         TabIndex        =   53
         Top             =   2340
         Width           =   495
      End
      Begin VB.Label lblApprDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5340
         TabIndex        =   51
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
         TabIndex        =   50
         Top             =   3600
         Width           =   1485
      End
      Begin VB.Label lblApprDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ได้รับอนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   870
         TabIndex        =   49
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
         TabIndex        =   42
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
         Left            =   8715
         TabIndex        =   41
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
         Left            =   6675
         TabIndex        =   40
         Top             =   1230
         Width           =   1815
      End
      Begin VB.Label lblExpTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็นงบ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1515
         TabIndex        =   39
         Top             =   1965
         Width           =   480
      End
      Begin VB.Label lblExpFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จากงบ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1545
         TabIndex        =   38
         Top             =   1560
         Width           =   450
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
         TabIndex        =   37
         Top             =   855
         Width           =   870
      End
      Begin VB.Label lblTransferDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1305
         TabIndex        =   36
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
         TabIndex        =   35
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
      Left            =   6540
      TabIndex        =   21
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   9000
      TabIndex        =   5
      Top             =   6600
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
      Left            =   6540
      TabIndex        =   4
      Top             =   6600
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS108"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS108"
Private Const SCREEN_ID = "ACCS108"
Private Const TITLE_NAME = "ถัวจ่ายเงินงบประมาณ"

Private Const CONST_MSKDATE = 0
Private Const CONST_MSKAPPRDATE = 1
Private Const CONST_MSKDOCDATE = 2

Private Const UNCHECKED = 0
Private Const CHECKED = 1

Private mFromEXPID As String
Private mToEXPID As String

Private Const ENABLE = True
Private Const DISABLE = False

Private MainMode As Enum_ScrMode
Private TransferID As String

Private Enum TransDesc
   C_TRANSFER_ID = 0
   C_BUDGET_YEAR
   C_ORG_ID
   C_ORG_CODE
   C_ORG_NAME
   C_TRANSFER_DATE
   C_FROM_EXP_ID
   C_TO_EXP_ID
   C_FR_EXP_CODE
   C_FR_EXP_NAME
   C_TO_EXP_CODE
   C_TO_EXP_NAME
   C_TRANSFER_AMT
   C_STAGE
   C_FROM_BF_AMT
   C_FROM_CF_AMT
   C_TO_BF_AMT
   C_TO_CF_AMT
   C_APPR_DATE
   C_APPR_DOC_NO
   C_APPR_DOC_DATE
   C_REMARK
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Private mCOrg As clsOrg
Private mTransferID As String
Private mDocStage As String

Private CurrentBudgetYear As String
Private pEXP_ID() As String

Private mClsExpense As clsExpense

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   chkAppr.Enabled = False

   If Not mCOrg.ORG_ID = gUser.ORG_ID Then
      cmdFind.Enabled = False
      mskOrgCode.Enabled = False
      txtOrgName.Enabled = False
   End If

   Select Case ScrMode
      Case Initial:
         mskOrgCode.Enabled = False
         txtOrgName.Enabled = False
         cmdFind.Enabled = False
         
         cboBudgetYear.Enabled = False
         mskTransferDate.Enabled = False
         cmdCalen(CONST_MSKDATE).Enabled = False
         
         cboExpName(IDX.I_FR).Enabled = False
         cboExpName(IDX.I_TO).Enabled = False
         
         txtTransferAmt.Enabled = False
               
         mskApprDate.Enabled = False
         cmdCalen(CONST_MSKAPPRDATE).Enabled = False
               
         mskApprDate.Enabled = False
         cmdCalen(CONST_MSKAPPRDATE).Enabled = False
         txtDocNo.Enabled = False
         mskApprDocDate.Enabled = False
         cmdCalen(CONST_MSKDOCDATE).Enabled = False
         
         txtRemark.Enabled = False
         cmdConfirm.Visible = False
         
         cmdApprTrans.Visible = False
         cmdCancelAppr.Visible = False
         
      Case Ready:
         mskOrgCode.Enabled = False
         txtOrgName.Enabled = False
         cmdFind.Enabled = False
            
         cboBudgetYear.Enabled = False
         mskTransferDate.Enabled = False
         cmdCalen(CONST_MSKDATE).Enabled = False
         cboExpName(IDX.I_FR).Enabled = False
         cboExpName(IDX.I_TO).Enabled = False
         txtTransferAmt.Enabled = False
               
         mskApprDate.Enabled = False
         cmdCalen(CONST_MSKAPPRDATE).Enabled = False
               
         mskApprDate.Enabled = False
         cmdCalen(CONST_MSKAPPRDATE).Enabled = False
         txtDocNo.Enabled = False
         mskApprDocDate.Enabled = False
         cmdCalen(CONST_MSKDOCDATE).Enabled = False
   
         txtRemark.Enabled = False
         cmdConfirm.Visible = False
         
         If (gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            
            If mDocStage = CONST_STAGE_APPROVE_DOCUMENT Then
               cmdApprTrans.Visible = False
               cmdCancelAppr.Visible = True
               cmdCancelAppr.Enabled = cBoolTag(cmdCancel.tag)
            ElseIf mDocStage = CONST_STAGE_DRAFT_DOCUMENT Then
               cmdApprTrans.Visible = True
               cmdApprTrans.Enabled = cBoolTag(cmdApprTrans.tag)
               cmdCancelAppr.Visible = False
            End If
         Else
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            
            If mDocStage = CONST_STAGE_APPROVE_DOCUMENT Then
               cmdApprTrans.Visible = False
               cmdCancelAppr.Visible = True
               cmdCancelAppr.Enabled = False
            ElseIf mDocStage = CONST_STAGE_DRAFT_DOCUMENT Then
               cmdApprTrans.Visible = True
               cmdApprTrans.Enabled = False
               cmdCancelAppr.Visible = False
            End If
         End If
         
      Case Add:
         If gUser.ORG_CENTER = "Y" Then
            mskOrgCode.Enabled = True
            txtOrgName.Enabled = False
            cmdFind.Enabled = True
         Else
            mskOrgCode.Enabled = False
            txtOrgName.Enabled = False
            cmdFind.Enabled = False
         End If
         
         '/* Draft Zone */
         cboBudgetYear.Enabled = True
         mskTransferDate.Enabled = True
         cmdCalen(CONST_MSKDATE).Enabled = True
         cboExpName(IDX.I_FR).Enabled = True
         cboExpName(IDX.I_TO).Enabled = True
         txtTransferAmt.Enabled = True
               
         '/* Approve Zone */
         mskApprDate.Enabled = False
         cmdCalen(CONST_MSKAPPRDATE).Enabled = False
               
         txtDocNo.Enabled = False
         mskApprDocDate.Enabled = False
         cmdCalen(CONST_MSKDOCDATE).Enabled = False
         
         cmdConfirm.Visible = False
         
         cmdApprTrans.Visible = False
         cmdCancelAppr.Visible = False
         
         txtRemark.Enabled = True
         
      Case edit:
         Select Case mDocStage
            Case CONST_STAGE_APPROVE_DOCUMENT
            
               '/* Draft Zone */
               cboBudgetYear.Enabled = False
               mskTransferDate.Enabled = False
               cmdCalen(CONST_MSKDATE).Enabled = False
               cboExpName(IDX.I_FR).Enabled = False
               cboExpName(IDX.I_TO).Enabled = False
               txtTransferAmt.Enabled = False
               
               '/* Approve Zone */
               mskApprDate.Enabled = False
               cmdCalen(CONST_MSKAPPRDATE).Enabled = False
               
               txtDocNo.Enabled = True
               mskApprDocDate.Enabled = True
               cmdCalen(CONST_MSKDOCDATE).Enabled = True
               
            Case CONST_STAGE_DRAFT_DOCUMENT
               If chkAppr.value = 0 Then
               
                  If gUser.ORG_CENTER = "Y" Then
                     mskOrgCode.Enabled = True
                     txtOrgName.Enabled = True
                     cmdFind.Enabled = True
                  Else
                     mskOrgCode.Enabled = False
                     txtOrgName.Enabled = False
                     cmdFind.Enabled = False
                  End If
         
                  '/* Draft Zone */
                  cboBudgetYear.Enabled = True
                  mskTransferDate.Enabled = True
                  cmdCalen(CONST_MSKDATE).Enabled = True
                  cboExpName(IDX.I_FR).Enabled = True
                  cboExpName(IDX.I_TO).Enabled = True
                  txtTransferAmt.Enabled = True
                  
                  '/* Approve Zone */
                  mskApprDate.Enabled = False
                  cmdCalen(CONST_MSKAPPRDATE).Enabled = False
                  
                  txtDocNo.Enabled = False
                  mskApprDocDate.Enabled = False
                  cmdCalen(CONST_MSKDOCDATE).Enabled = False
               Else
                  mskOrgCode.Enabled = False
                  cmdFind.Enabled = False
               
                  '/* Draft Zone */
                  cboBudgetYear.Enabled = False
                  mskTransferDate.Enabled = False
                  cmdCalen(CONST_MSKDATE).Enabled = False
                  cboExpName(IDX.I_FR).Enabled = False
                  cboExpName(IDX.I_TO).Enabled = False
                  txtTransferAmt.Enabled = False
                  
                  '/* Approve Zone */
                  mskApprDate.Enabled = True
                  cmdCalen(CONST_MSKAPPRDATE).Enabled = True
                  
                  txtDocNo.Enabled = True
                  mskApprDocDate.Enabled = True
                  cmdCalen(CONST_MSKDOCDATE).Enabled = True
               End If
         End Select
         
         cmdConfirm.Visible = False
         
         cmdApprTrans.Visible = False
         cmdCancelAppr.Visible = False
         
         txtRemark.Enabled = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateApprData() As Boolean
On Error GoTo ErrHandle

ValidateApprData = False

   If txtDocNo.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Enabled = True Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskApprDocDate.text, lblApprDocDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskApprDocDate.Visible And mskApprDocDate.Enabled Then
         mskApprDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date_Compare(mskApprDocDate.text, mskTransferDate.text _
                                 , lblApprDocDate.Caption, lblTransferDate.Caption _
                                 , DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskApprDocDate.Visible And mskApprDocDate.Enabled Then
         mskApprDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskApprDate.text, lblApprDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskApprDate.Visible And mskApprDate.Enabled Then
         mskApprDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date_Compare(mskApprDate.text, mskApprDocDate.text _
                                 , lblApprDate.Caption, lblApprDocDate.Caption _
                                 , DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskApprDate.Visible And mskApprDate.Enabled Then
         mskApprDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateApprData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprData")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If mskOrgCode.text = gConstOrgAddressFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Enabled = True Then cboBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskTransferDate.text, lblTransferDate.Caption, True, True) Then
      'Call GetResMsg(0, GetMsg(Missing_Data, lblTransferDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskTransferDate.Visible And mskTransferDate.Enabled Then
         mskTransferDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboExpName(IDX.I_FR).text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblExpFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(IDX.I_FR).Enabled = True Then cboExpName(IDX.I_FR).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboExpName(IDX.I_TO).text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblExpTo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(IDX.I_TO).Enabled = True Then cboExpName(IDX.I_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Dim ExpFrListIndex As Integer, ExpToListIndex As Integer
   ExpFrListIndex = GetListIndexByText(cboExpName(IDX.I_FR))
   ExpToListIndex = GetListIndexByText(cboExpName(IDX.I_TO))
   
   If ExpFrListIndex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblExpFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(IDX.I_FR).Visible And cboExpName(IDX.I_FR).Enabled Then
         cboExpName(IDX.I_FR).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ExpToListIndex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblExpTo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(IDX.I_TO).Visible And cboExpName(IDX.I_TO).Enabled Then
         cboExpName(IDX.I_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ExpFrListIndex = ExpToListIndex Then
      Call GetResMsg(0, "ไม่สามารถเลือก ถัวจ่าย จากงบ และ เป็นงบ เหมือนกันได้", "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName(IDX.I_TO).Visible And cboExpName(IDX.I_TO).Enabled Then
         cboExpName(IDX.I_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtTransferAmt.text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTransferAmt.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTransferAmt.Enabled = True Then txtTransferAmt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If val(UnFormat_Number(txtCfAmtFR.text)) < 0 Then
      Call GetResMsg(0, "วงเงินคงเหลือ ไม่พอ ถัวจ่าย", "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTransferAmt.Enabled = True Then txtTransferAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
           
ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SetAprroveZone(ByVal Enabled As Boolean, Optional ByVal FromChkAppr As Boolean, Optional ByVal DocStage As String) As Boolean
On Error GoTo ErrHandle

SetAprroveZone = False

   If Not Enabled Then
      If Not FromChkAppr Then
         chkAppr.Enabled = False
      End If
      mskApprDate.Enabled = False
      mskApprDocDate.Enabled = False
      cmdCalen(CONST_MSKAPPRDATE).Enabled = False
      cmdCalen(CONST_MSKDOCDATE).Enabled = False
      txtDocNo.Enabled = False
      
      lblApprDate.Enabled = False
      lblApprDocDate.Enabled = False
      lblDocNo.Enabled = False
      
   Else
      If Not FromChkAppr Then
         chkAppr.Enabled = True
      End If
      mskApprDate.Enabled = True
      mskApprDocDate.Enabled = True
      cmdCalen(CONST_MSKAPPRDATE).Enabled = True
      cmdCalen(CONST_MSKDOCDATE).Enabled = True
      txtDocNo.Enabled = True
      
      lblApprDate.Enabled = True
      lblApprDocDate.Enabled = True
      lblDocNo.Enabled = True

   End If
   
   If DocStage = CONST_STAGE_APPROVE_DOCUMENT Then
      chkAppr.Enabled = False
      mskApprDate.Enabled = False
   ElseIf DocStage = CONST_STAGE_DRAFT_DOCUMENT Then
   ElseIf DocStage = "" Then
   End If

SetAprroveZone = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableAprroveZone")
   Err.Raise gErrhandler.LastErrNo, "DisableAprroveZone", gErrhandler.LastErrMsg
End Function

Private Function UpdateStageTrans(ByVal ToStage As String) As Boolean
On Error GoTo ErrHandle

Dim lngSin As Long
Dim lngSout As Long
Dim Rowcount As Long
Dim Colcount As Long
Dim sData As String
Dim pData() As String
Dim sServiceName As String
   
Dim sTransferID As String
Dim sApprDate As String
Dim sApprDocNo As String
Dim sApprDocDate As String
Dim sRemark As String

Dim sStage As String

   UpdateStageTrans = False
   sServiceName = "A1_ApprTransferMoney"
   
   sTransferID = mTransferID
   sApprDate = DateDMY2YMD(Trim$(mskApprDate.text))
   sApprDocNo = Trim$(txtDocNo.text)
   sApprDocDate = DateDMY2YMD(Trim$(mskApprDocDate.text))
   sRemark = Trim$(txtRemark.text)
   sStage = ToStage
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", sTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", sApprDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_NO", sApprDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_DATE", sApprDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   If lngSout = RET_OK Then
      Call MsgBox("อนุมัติ ถัวจ่าย เสร็จสิ้น", vbOKOnly)
   End If
   
   UpdateStageTrans = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateStageTrans")
   Err.Raise gErrhandler.LastErrNo, "UpdateStageTrans", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

Dim lngSin As Long
Dim lngSout As Long
Dim Rowcount As Long
Dim Colcount As Long
Dim sData As String
Dim pData() As String
Dim sServiceName As String
   
Dim sTransferID As String

   DeleteData = False
   
   sServiceName = "A1_DelTransferMoney"
   sTransferID = mTransferID 'From Global Variable
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", sTransferID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Confirm) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function TransactionData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim Rowcount As Long
Dim Colcount As Long
Dim sData As String
Dim pData() As String
Dim sServiceName As String

'Service Input
Dim sTransferID As String
Dim sBudgetYear As String
Dim sTransferDate As String
Dim sFromExpID As String
Dim sToExpID As String
Dim sTransferAmt As String
Dim sStage As String
Dim sFromBFAmt As String
Dim sFromCFAmt As String
Dim sToBFAmt As String
Dim sToCFAmt As String

Dim sApprDate As String
Dim sApprDocNo As String
Dim sApprDocDate As String
Dim sRemark As String

Dim cboFromListIndex As Integer
Dim cboToListIndex As Integer

Dim TmpVal As String

TransactionData = False

   If MainMode = Add Then
      sServiceName = "A1_InsTransferMoney"
      sTransferID = ""
   ElseIf MainMode = edit Then
      sServiceName = "A1_UpdTransferMoney"
      sTransferID = mTransferID 'เก็บไวตั้งแต่ตอน GetTransferDesc
   End If
   
   cboFromListIndex = GetListIndexByText(cboExpName(IDX.I_FR))
   cboToListIndex = GetListIndexByText(cboExpName(IDX.I_TO))
   
   sBudgetYear = cboBudgetYear.text
   sTransferDate = DateDMY2YMD(Trim$(mskTransferDate.text))
      
   sTransferAmt = Format(Trim$(txtTransferAmt.text))
   sStage = IIf(chkAppr.value = CHECKED, "A", "D")
   sFromBFAmt = UnFormat_Number(txtBFAmtFR.text)
   sFromCFAmt = UnFormat_Number(txtCfAmtFR.text)
   sToBFAmt = UnFormat_Number(txtBFAmtTO.text)
   sToCFAmt = UnFormat_Number(txtCfAmtTO.text)
   
   sFromExpID = mClsExpense.EXP_ID(cboFromListIndex, IDX.I_FR)
   sToExpID = mClsExpense.EXP_ID(cboToListIndex, IDX.I_TO)
   
   sApprDate = IIf(mskApprDate.text <> gConstMskDate, DateDMY2YMD(Trim$(mskApprDate.text)), "")
   sApprDocNo = IIf(txtDocNo.text <> "", Trim$(txtDocNo.text), "")
   sApprDocDate = IIf(mskApprDocDate.text <> gConstMskDate, DateDMY2YMD(Trim$(mskApprDocDate.text)), "")
   sRemark = Trim$(txtRemark.text)

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", sTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_DATE", sTransferDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_EXP_ID", sFromExpID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_EXP_ID", sToExpID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_AMT", sTransferAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_BF_AMT", sFromBFAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CF_AMT", sFromCFAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_BF_AMT", sToBFAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_CF_AMT", sToCFAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", sApprDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_NO", sApprDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_DATE", sApprDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If MainMode = Add Then
      If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   ElseIf MainMode = edit Then
      If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   
   TransferID = SASDGetValue(gSaSc, lngSout, "TRANSFER_ID")
   
TransactionData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "TransactionData")
   Err.Raise gErrhandler.LastErrNo, "TransactionData", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetCtrlProperty(mskTransferDate, TabIndex)
   Call SetCtrlProperty(cmdCalen(CONST_MSKDATE), TabIndex)
   
   Call SetCtrlProperty(cboExpName(IDX.I_FR), TabIndex)
   Call SetSmartTextBoxProperty(txtBFAmtFR, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtCfAmtFR, TabIndex, True, eCurrency)
   
   Call SetCtrlProperty(cboExpName(IDX.I_TO), TabIndex)
   Call SetSmartTextBoxProperty(txtBFAmtTO, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtCfAmtTO, TabIndex, True, eCurrency)
   
   Call SetSmartTextBoxProperty(txtTransferAmt, TabIndex, , eCurrency)
   
   Call SetCtrlProperty(chkAppr, TabIndex)
     
   Call SetSmartTextBoxProperty(txtDocNo, TabIndex, , , gMaxLengthName)
   
   Call SetCtrlProperty(mskApprDocDate, TabIndex)
   Call SetCtrlProperty(cmdCalen(CONST_MSKDOCDATE), TabIndex)
   
   Call SetCtrlProperty(mskApprDate, TabIndex)
   Call SetCtrlProperty(cmdCalen(CONST_MSKAPPRDATE), TabIndex)
   
   Call SetSmartTextBoxProperty(txtRemark, TabIndex, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(cmdAdd, TabIndex)
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdDelete, TabIndex)
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdApprTrans, TabIndex)
   Call SetCtrlProperty(cmdCancelAppr, TabIndex)
   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdConfirm, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function GetTransferData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim Rowcount As Long
Dim Colcount As Long
Dim sData As String
Dim pData() As String

Dim sServiceName As String
Dim sServiceOptions As String

Dim sVal As clsPipeData
   
GetTransferData = False
   
   sServiceName = "A1_GetTransferMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", TransferID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, row_count))
   Colcount = val(SASDGetValue(gSaSc, lngSout, COL_COUNT))
   Set sVal = New clsPipeData
   Call sVal.init(gSaSc, columnpipe, Rowcount, TransDesc.C_COUNT, lngSout)
   
   Call sVal.SetValue(TransDesc.C_TRANSFER_ID, "TRANSFER_ID")
   Call sVal.SetValue(TransDesc.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call sVal.SetValue(TransDesc.C_ORG_ID, "ORG_ID")
   Call sVal.SetValue(TransDesc.C_ORG_CODE, "ORG_CODE")
   Call sVal.SetValue(TransDesc.C_ORG_NAME, "ORG_NAME")
   Call sVal.SetValue(TransDesc.C_TRANSFER_DATE, "TRANSFER_DATE")
   Call sVal.SetValue(TransDesc.C_FROM_EXP_ID, "FROM_EXP_ID")
   Call sVal.SetValue(TransDesc.C_TO_EXP_ID, "TO_EXP_ID")
   Call sVal.SetValue(TransDesc.C_FR_EXP_CODE, "FR_EXP_CODE")
   Call sVal.SetValue(TransDesc.C_FR_EXP_NAME, "FR_EXP_NAME")
   Call sVal.SetValue(TransDesc.C_TO_EXP_CODE, "TO_EXP_CODE")
   Call sVal.SetValue(TransDesc.C_TO_EXP_NAME, "TO_EXP_NAME")
   Call sVal.SetValue(TransDesc.C_TRANSFER_AMT, "TRANSFER_AMT")
   Call sVal.SetValue(TransDesc.C_STAGE, "STAGE")
   Call sVal.SetValue(TransDesc.C_FROM_BF_AMT, "FROM_BF_AMT")
   Call sVal.SetValue(TransDesc.C_FROM_CF_AMT, "FROM_CF_AMT")
   Call sVal.SetValue(TransDesc.C_TO_BF_AMT, "TO_BF_AMT")
   Call sVal.SetValue(TransDesc.C_TO_CF_AMT, "TO_CF_AMT")
   Call sVal.SetValue(TransDesc.C_APPR_DATE, "APPR_DATE")
   Call sVal.SetValue(TransDesc.C_APPR_DOC_NO, "APPR_DOC_NO")
   Call sVal.SetValue(TransDesc.C_APPR_DOC_DATE, "APPR_DOC_DATE")
   Call sVal.SetValue(TransDesc.C_REMARK, "REMARK")
   Call sVal.SetValue(TransDesc.C_CREATE_USER, "CREATE_USER")
   Call sVal.SetValue(TransDesc.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call sVal.SetValue(TransDesc.C_UPDATE_USER, "UPDATE_USER")
   Call sVal.SetValue(TransDesc.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   Call ClearField
   
   mDocStage = sVal.GetValue(TransDesc.C_STAGE)
   
   mTransferID = sVal.GetValue(TransDesc.C_TRANSFER_ID)
   mskOrgCode.text = Format_OrgAddress(sVal.GetValue(TransDesc.C_ORG_CODE))
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   
   cboBudgetYear.text = sVal.GetValue(TransDesc.C_BUDGET_YEAR)
   Call OnBudgetYearChange
    
   mskTransferDate.text = ThaiDate(sVal.GetValue(TransDesc.C_TRANSFER_DATE))
               
   txtCreateUser.text = sVal.GetValue(TransDesc.C_CREATE_USER)
   txtCreateDate.text = ThaiDate(sVal.GetValue(TransDesc.C_CREATE_DATETIME))
   txtUpdateUser.text = sVal.GetValue(TransDesc.C_UPDATE_USER)
   txtUpdateDate.text = ThaiDate(sVal.GetValue(TransDesc.C_UPDATE_DATETIME))
        
   If mDocStage = "A" Then 'ถ้า อนุมัติแล้ว จะเรียกมาจาก db a1_transfer_money
      chkAppr.value = CHECKED
      
      mFromEXPID = sVal.GetValue(TransDesc.C_FROM_EXP_ID)
      cboExpName(IDX.I_FR).text = sVal.GetValue(TransDesc.C_FR_EXP_NAME)
   
      mToEXPID = sVal.GetValue(TransDesc.C_TO_EXP_ID)
      cboExpName(IDX.I_TO).text = sVal.GetValue(TransDesc.C_TO_EXP_NAME)
      
      txtBFAmtFR.text = Format_Number(sVal.GetValue(TransDesc.C_FROM_BF_AMT), , True) 'เรียกมาจาก DB
      txtBFAmtTO.text = Format_Number(sVal.GetValue(TransDesc.C_TO_BF_AMT), , True)
      
   ElseIf mDocStage = "D" Then
      chkAppr.value = UNCHECKED
      mFromEXPID = sVal.GetValue(TransDesc.C_FROM_EXP_ID)
      cboExpName(IDX.I_FR).text = sVal.GetValue(TransDesc.C_FR_EXP_NAME)
      Call OnCboExpName(IDX.I_FR)
            
      mToEXPID = sVal.GetValue(TransDesc.C_TO_EXP_ID)
      cboExpName(IDX.I_TO).text = sVal.GetValue(TransDesc.C_TO_EXP_NAME)
      Call OnCboExpName(IDX.I_TO)
     
      GetTransferData = True
      GoTo BEFORE_EXIT
   End If
   
   mskApprDate.text = ThaiDate(sVal.GetValue(TransDesc.C_APPR_DATE))
   txtDocNo.text = sVal.GetValue(TransDesc.C_APPR_DOC_NO)
   mskApprDocDate.text = ThaiDate(sVal.GetValue(TransDesc.C_APPR_DOC_DATE))
   txtRemark.text = sVal.GetValue(TransDesc.C_REMARK)
      
GetTransferData = True

BEFORE_EXIT:
   txtTransferAmt.text = Format_Number(sVal.GetValue(TransDesc.C_TRANSFER_AMT), , True)
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetTransferDesc")
   Err.Raise gErrhandler.LastErrNo, "GetTransferDesc", gErrhandler.LastErrMsg
End Function

Private Function CalculateEXPTransfer() As Boolean
On Error GoTo ErrHandle

   txtCfAmtFR.text = val(UnFormat_Number(txtBFAmtFR.text)) - val(UnFormat_Number(txtTransferAmt.text))
   txtCfAmtTO.text = val(UnFormat_Number(txtBFAmtTO.text)) + val(UnFormat_Number(txtTransferAmt.text))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateEXPTransfer")
   Err.Raise gErrhandler.LastErrNo, "CalculateEXPTransfer", gErrhandler.LastErrMsg
End Function

Private Function ClearField(Optional ClearOrg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim obj As control

   cboExpName(IDX.I_FR).listindex = -1: cboExpName(IDX.I_FR).text = ""
   cboExpName(IDX.I_TO).listindex = -1: cboExpName(IDX.I_TO).text = ""
   
   If ClearOrg And gUser.ORG_CENTER = "Y" Then
      mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.Org_Name
   End If
   
   For Each obj In Me
      If obj.name = "mskOrgCode" Or obj.name = "txtOrgName" Then
         GoTo CONTINUE
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.text = gConstMskDate
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = UNCHECKED
      ElseIf TypeOf obj Is SmartTextBox Then
         obj.text = ""
      End If
CONTINUE:
   Next obj

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function

Private Function ClearApproveField() As Boolean
On Error GoTo ErrHandle

   chkAppr.value = UNCHECKED
   mskApprDate.text = gConstMskDate
   txtDocNo.text = ""
   mskApprDocDate.text = gConstMskDate
   txtRemark.text = ""

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function

Private Sub OnCboExpName(Index As Integer)
On Error GoTo ErrHandle
Dim cboListIndex As Integer

   If mDocStage = "A" Then GoTo BEFORE_EXIT

   cboListIndex = GetListIndexByText(cboExpName(Index))

   Select Case Index
      Case IDX.I_FR:
         txtBFAmtFR.text = Format_Number(mClsExpense.EXP_AVAIL_AMT(cboListIndex, , IDX.I_FR), , True)
      Case IDX.I_TO:
         txtBFAmtTO.text = Format_Number(mClsExpense.EXP_AVAIL_AMT(cboListIndex, , IDX.I_TO), , True)
   End Select

   Call CalculateEXPTransfer
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboExpName")
   Err.Raise gErrhandler.LastErrNo, "OnCboExpName", gErrhandler.LastErrMsg
End Sub

Private Sub OnBudgetYearChange()
On Error GoTo ErrHandle

   Set mClsExpense = New clsExpense
   Call mClsExpense.init(mCOrg.ORG_ID, cboBudgetYear.text)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_FR), False)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_TO), False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnBudgetYearChange")
   Err.Raise gErrhandler.LastErrNo, "OnBudgetYearChange", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnBudgetYearChange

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

   Call OnBudgetYearChange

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

'####################### EVENT ZONE ############################
Private Sub cboExpName_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCboExpName(Index)
   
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

   Call OnCboExpName(Index)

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

   If chkAppr.value = CHECKED Then

      Call SetAprroveZone(ENABLE, True)
   Else

      Call SetAprroveZone(DISABLE, True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   MainMode = Add
   mDocStage = "" 'Reset
   
   Call ClearField(True)
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   Call cboBudgetYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprTrans_Click()
On Error GoTo ErrHandle

   MainMode = edit
   
   chkAppr.Enabled = True
   chkAppr.value = CHECKED
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

   cmdSave.Visible = False: cmdConfirm.Visible = True: cmdConfirm.Enabled = True
   
   If txtDocNo.Visible And txtDocNo.Enabled Then
      txtDocNo.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprTrans_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case (Index)
      Case CONST_MSKDATE:
         Call ClickCalendar(mskTransferDate)
         If Not mLock Is Nothing Then mLock.UnlockUI
         If mskTransferDate.Enabled Then mskTransferDate.SetFocus

      Case CONST_MSKAPPRDATE:
         Call ClickCalendar(mskApprDate)
         If Not mLock Is Nothing Then mLock.UnlockUI
         If mskApprDate.Enabled Then mskApprDate.SetFocus

      Case CONST_MSKDOCDATE:
         Call ClickCalendar(mskApprDocDate)
         If Not mLock Is Nothing Then mLock.UnlockUI
         If mskApprDocDate.Enabled Then mskApprDocDate.SetFocus

   End Select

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MainMode = Add Then
      MainMode = Initial
      Call ClearField
   ElseIf MainMode = edit Then
      MainMode = Ready
      
      If Not GetTransferData Then GoTo BEFORE_EXIT
      
      If cmdSave.Visible = True And cmdConfirm.Visible = False Then
      
      ElseIf cmdConfirm.Enabled = True And cmdSave.Visible = False Then
         cmdConfirm.Visible = False
         If mDocStage = CONST_STAGE_DRAFT_DOCUMENT Then
            Call ClearApproveField
         End If
      End If
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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

   If Not UpdateStageTrans("D") Then GoTo BEFORE_EXIT
   If Not GetTransferData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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

   If Not ValidateApprData Then GoTo BEFORE_EXIT
   If Not UpdateStageTrans("A") Then GoTo BEFORE_EXIT

   If Not GetTransferData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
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

   sDetail = "ขออนุมัติ จากงบ " & cboExpName(IDX.I_FR).text & " ถัวจ่ายให้ " & cboExpName(IDX.I_TO) & " จำนวนเงิน " & txtTransferAmt.text & " บาท "

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not DeleteData Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   Call ClearField
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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
   
   MainMode = edit
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
      cboBudgetYear.SetFocus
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, ONLY_CENTER_ORG) Then GoTo BEFORE_EXIT
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
   cboBudgetYear.listindex = 0
   Call mClsExpense.init(mCOrg.ORG_ID, cboBudgetYear.text)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_FR), True)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_TO), True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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

Dim frm As frmACCS108s
Set frm = New frmACCS108s

   Call ClearField
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      TransferID = frm.P_TRANSFER_ID
   Else
      GoTo BEFORE_EXIT
   End If
   
   Set frm = Nothing

   If Not GetTransferData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)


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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If CBool(chkAppr.value) Then
      If Not ValidateApprData Then GoTo BEFORE_EXIT
   Else
      If Not ValidateData Then GoTo BEFORE_EXIT
   End If
   
   If Not TransactionData Then GoTo BEFORE_EXIT
   If Not GetTransferData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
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
   Set mCOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdApprTrans.tag = "APPROVE"
   cmdCancelAppr.tag = "C_APPROVE"
   
   cmdCancelAppr.Left = cmdApprTrans.Left
   cmdCancelAppr.Visible = False
      
   Set mClsExpense = New clsExpense

   MainMode = Initial
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   Call LoadP2PicCalen(cmdCalen(CONST_MSKDATE), _
                       cmdCalen(CONST_MSKAPPRDATE), _
                       cmdCalen(CONST_MSKDOCDATE))
   ' Default Value
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   mCOrg.ORG_ID = gUser.ORG_ID
   
   If gUser.ORG_CENTER = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   Call mClsExpense.init(gUser.ORG_ID, cboBudgetYear.text)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_FR), False)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_TO), False)
   
   Call ClearField
   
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
   Set mClsExpense = Nothing
   'Set frmACCS107 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   mskOrgCode.tag = ""
   txtOrgName.text = ""
   
   cboBudgetYear.Clear
   cboExpName(0).Clear
   cboExpName(1).Clear
   
   ClearField (False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_CENTER_ORG) Then
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   txtOrgName.text = mCOrg.Org_Name
   
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
   cboBudgetYear.listindex = 0
   Call mClsExpense.init(mCOrg.ORG_ID, cboBudgetYear.text)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_FR), False)
   Call mClsExpense.LoadData_CboExpenseName(cboExpName(IDX.I_TO), False)
   
   cboExpName(IDX.I_FR).listindex = -1
   cboExpName(IDX.I_TO).listindex = -1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskApprDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskApprDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskApprDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskApprDocDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskApprDocDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskApprDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskTransferDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskTransferDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskTransferDate_GotFocus")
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

Private Sub txtTransferAmt_Change()
On Error GoTo ErrHandle

   Call CalculateEXPTransfer

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTransferAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTransferAmt_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtTransferAmt)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTransferAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
