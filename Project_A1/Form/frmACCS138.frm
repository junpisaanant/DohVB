VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS138 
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
      Begin EMS.ComboSelect cboExpName 
         Height          =   315
         Index           =   1
         Left            =   2670
         TabIndex        =   51
         Top             =   2250
         Width           =   3525
         _ExtentX        =   6218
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
         Left            =   2670
         TabIndex        =   50
         Top             =   1800
         Width           =   3525
         _ExtentX        =   6218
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
         Left            =   3855
         Style           =   1  'Graphical
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   4020
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Index           =   1
         Left            =   7725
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
         Left            =   2685
         TabIndex        =   41
         Top             =   3120
         Width           =   855
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   3435
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   435
         Width           =   375
      End
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         Left            =   2685
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   870
         Width           =   1215
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Index           =   0
         Left            =   3885
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1320
         Width           =   375
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   795
         Left            =   2685
         TabIndex        =   19
         Top             =   4500
         Width           =   7695
         _ExtentX        =   13573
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
         Height          =   405
         Left            =   120
         TabIndex        =   10
         Top             =   6150
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   0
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
            Top             =   0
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
            Left            =   6420
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   0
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
            Left            =   9600
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   0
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
            Left            =   5700
            TabIndex        =   18
            Top             =   0
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   17
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   16
            Top             =   0
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   15
            Top             =   0
            Width           =   555
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   2685
         TabIndex        =   25
         Top             =   1320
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
         Left            =   2685
         TabIndex        =   26
         Top             =   2700
         Width           =   2295
         _ExtentX        =   4048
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
         Left            =   6555
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   1800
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
         Left            =   6555
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   2250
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
         Left            =   8715
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   1800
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
         Left            =   8715
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   2250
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
         Left            =   3855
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
         Left            =   2685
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
         Left            =   2685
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
         Left            =   6555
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
         Left            =   2685
         TabIndex        =   46
         Top             =   4020
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   5985
         TabIndex        =   49
         Top             =   3600
         Width           =   480
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสารขออนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1110
         TabIndex        =   48
         Top             =   3600
         Width           =   1485
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ได้รับอนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   1470
         TabIndex        =   47
         Top             =   4080
         Width           =   1125
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1905
         TabIndex        =   40
         Top             =   495
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "วงเงินคงเหลือหลังถัวจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8475
         TabIndex        =   39
         Top             =   1560
         Width           =   2175
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "วงเงินคงเหลือก่อนถัวจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6315
         TabIndex        =   38
         Top             =   1560
         Width           =   2175
      End
      Begin VB.Label lblExp 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็นรายการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1755
         TabIndex        =   37
         Top             =   2310
         Width           =   840
      End
      Begin VB.Label lblExp 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากรายการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1785
         TabIndex        =   36
         Top             =   1860
         Width           =   810
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1725
         TabIndex        =   35
         Top             =   930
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
         Left            =   1905
         TabIndex        =   34
         Top             =   1380
         Width           =   690
      End
      Begin VB.Label lblTransferAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1830
         TabIndex        =   33
         Top             =   2760
         Width           =   765
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1920
         TabIndex        =   20
         Top             =   4500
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
      Left            =   6540
      TabIndex        =   4
      Top             =   6600
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS138"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS138"
Private Const SCREEN_ID = "ACCS138"
Private Const TITLE_NAME = "ถัวจ่ายวงเงินงบประมาณ"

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

Private iMode As Enum_ScrMode

Private mCOrg As clsOrg
Private mDocStage As String
Private mTransferID As String
Private CurrentBudgetYear As String

Private mCAExpense As CgrdArray

'--------------------------- FUNCTION --------------------------------

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   chkAppr.Enabled = False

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
            
            Case Ready
               Select Case mDocStage
                  Case "D"
                     cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
                     cmdApprTrans.Visible = True: cmdApprTrans.Enabled = cBoolTag(cmdApprTrans.tag)
                     cmdConfirm.Visible = False: cmdConfirm.Enabled = False
                     
                  Case "A"
                     cmdCancelAppr.Visible = True: cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
                     cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
                     cmdConfirm.Visible = False: cmdConfirm.Enabled = False
                     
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
         
         mLock.UnlockUI
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         Else
            If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
               cboBudgetYear.SetFocus
            End If
         End If
      
      Case edit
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
               
               mskDate(1).Enabled = False: cmdCalen(1).Enabled = False: lblDate(1).ForeColor = CONST_TEXT_BLACK
               mskDate(2).Enabled = False: cmdCalen(2).Enabled = False: lblDate(2).ForeColor = CONST_TEXT_BLACK
            
            Case "A"
               mskOrgCode.Enabled = False: lblOrg.ForeColor = CONST_TEXT_BLACK: cmdFindOrg.Enabled = False
               cboBudgetYear.Enabled = False: lblBudgetYear.ForeColor = CONST_TEXT_BLACK
               mskDate(0).Enabled = False: cmdCalen(0).Enabled = False: lblDate(0).ForeColor = CONST_TEXT_BLACK
               
               cboExpName(0).Enabled = False: lblExp(0).ForeColor = CONST_TEXT_BLACK
               cboExpName(1).Enabled = False: lblExp(1).ForeColor = CONST_TEXT_BLACK
               
               txtTransferAmt.Enabled = False: lblTransferAmt.ForeColor = CONST_TEXT_BLACK
               
               txtDocNo.Enabled = True: lblDocNo.ForeColor = CONST_TEXT_BLUE
               
               mskDate(1).Enabled = True: cmdCalen(1).Enabled = True: lblDate(1).ForeColor = CONST_TEXT_BLUE
               mskDate(2).Enabled = True: cmdCalen(2).Enabled = True: lblDate(2).ForeColor = CONST_TEXT_BLUE
               
         End Select
         
         txtRemark.Enabled = True
         
         cmdCancelAppr.Visible = False: cmdCancelAppr.Enabled = False
         cmdApprTrans.Visible = False: cmdApprTrans.Enabled = False
         cmdConfirm.Visible = False: cmdConfirm.Enabled = False
         
         mLock.UnlockUI
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         ElseIf cboBudgetYear.Visible And cboBudgetYear.Enabled Then
            cboBudgetYear.SetFocus
         ElseIf txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
      
      Case accept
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
         cmdConfirm.Visible = True: cmdConfirm.Enabled = True
         
         mLock.UnlockUI
         If txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
   End Select
   
   If (gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then
      '      cmdDelete.Enabled = cBoolTag(cmdDelete.Tag)
      '      cmdEdit.Enabled = cBoolTag(cmdEdit.Tag)
   Else
      cmdDelete.Enabled = False
      cmdEdit.Enabled = False
      cmdApprTrans.Enabled = False
      cmdCancelAppr.Enabled = False
   End If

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
   Call SetSmartTextBoxProperty(txtDocNo, i, , , 100)
   
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdCalen(1), i)
   
   Call SetCtrlProperty(mskDate(2), i)
   Call SetCtrlProperty(cmdCalen(2), i)
   
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   
   Call SetCtrlProperty(cmdApprTrans, i)
   Call SetCtrlProperty(cmdCancelAppr, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdConfirm, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
   
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.text = gUser.ORG_NAME
   
   cmdCancelAppr.Top = cmdApprTrans.Top
   cmdConfirm.Top = cmdSave.Top
   cmdCancel.Top = cmdExit.Top
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub PrepairData(Optional OrgChange As Boolean = True)
   On Error GoTo ErrHandle

   Dim sBudgetYear As String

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
      
      txtOrgName.text = mCOrg.ORG_NAME
      cboBudgetYear.Clear
      
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, IIf(mCOrg.ORG_CENTER = FLAG_Y, B_CENTER_BUDGET, B_BRANCH_BUDGET), mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
      
   End If
   
   sBudgetYear = cboBudgetYear.text

   cboExpName(0).Clear
   cboExpName(1).Clear
   txtBFAmt(0).text = "": txtCfAmt(0).text = ""
   txtBFAmt(1).text = "": txtCfAmt(1).text = ""

   cboExpName(0).Clear: cboExpName(1).Clear
   If Not mCAExpense Is Nothing Then
      Set mCAExpense = Nothing
   End If
   If Not LoadYearlyExpenses(sBudgetYear, mCAExpense) Then GoTo BEFORE_EXIT
   If Not LoadYearlyExpenseCombo(mCAExpense, cboExpName(0)) Then GoTo BEFORE_EXIT
   If Not LoadYearlyExpenseCombo(mCAExpense, cboExpName(1)) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrepairData")
   Err.Raise gErrhandler.LastErrNo, "PrepairData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDraft()
   On Error GoTo ErrHandle

   mTransferID = ""

   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.text = gUser.ORG_NAME
   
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
   txtDocNo.text = ""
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

   sServiceName = "A1_GetYearlyTransferMoney"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   mTransferID = SASDGetValue(gSaSc, lngSout, "TRANSFER_ID")
   mCOrg.ORG_ID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mCOrg.ORG_FULLCODE = SASDGetValue(gSaSc, lngSout, "ORG_CODE")
   mskOrgCode.text = Format_OrgAddress(mCOrg.ORG_FULLCODE)
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then
      GoTo BEFORE_EXIT
   End If
   mCOrg.ORG_NAME = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   txtOrgName.text = mCOrg.ORG_NAME
   
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, IIf(mCOrg.ORG_CENTER = FLAG_Y, B_CENTER_BUDGET, B_BRANCH_BUDGET), mCOrg.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   cboBudgetYear.text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   
   mskDate(0).text = ThaiDate(SASDGetValue(gSaSc, lngSout, "TRANSFER_DATE"))
      
   If Not mCAExpense Is Nothing Then
      Set mCAExpense = Nothing
   End If
   If Not LoadYearlyExpenses(cboBudgetYear.text, mCAExpense) Then GoTo BEFORE_EXIT
   If Not LoadYearlyExpenseCombo(mCAExpense, cboExpName(0)) Then GoTo BEFORE_EXIT
   If Not LoadYearlyExpenseCombo(mCAExpense, cboExpName(1)) Then GoTo BEFORE_EXIT
      
   cboExpName(0).text = SASDGetValue(gSaSc, lngSout, "FR_EXP_NAME")
   cboExpName(1).text = SASDGetValue(gSaSc, lngSout, "TO_EXP_NAME")
   
   mDocStage = SASDGetValue(gSaSc, lngSout, "STAGE")
   chkAppr.value = IIf(mDocStage = "A", 1, 0)
   
   txtTransferAmt.text = SASDGetValue(gSaSc, lngSout, "TRANSFER_AMT")
   
   txtBFAmt(0).text = SASDGetValue(gSaSc, lngSout, "FROM_BF_AMT")
   txtBFAmt(1).text = SASDGetValue(gSaSc, lngSout, "TO_BF_AMT")
   
   txtCfAmt(0).text = SASDGetValue(gSaSc, lngSout, "FROM_CF_AMT")
   txtCfAmt(0).text = SASDGetValue(gSaSc, lngSout, "TO_CF_AMT")
   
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

   sFromExpID = mCAExpense(cboExpName(0).listindex + 1, EXP_COL.C_EXP_ID)
   sToExpID = mCAExpense(cboExpName(1).listindex + 1, EXP_COL.C_EXP_ID)
   mStage = IIf(chkAppr.value = 1, "A", "D")

   sServiceName = "A1_InsYearlyTransferMoney"
   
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

   sFromExpID = mCAExpense(cboExpName(0).listindex + 1, EXP_COL.C_EXP_ID)
   sToExpID = mCAExpense(cboExpName(1).listindex + 1, EXP_COL.C_EXP_ID)
   mStage = IIf(chkAppr.value = 1, "A", "D")

   sServiceName = "A1_UpdYearlyTransferMoney"
   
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

   sServiceName = "A1_DelYearlyTransferMoney"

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

   sServiceName = "A1_ApprYearlyTransferMoney"
   sStage = "A"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   
   If Not Trim$(txtDocNo.text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not mskDate(1).text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", DateDMY2YMD(mskDate(1).text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not mskDate(2).text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "APPR_DOC_DATE", DateDMY2YMD(mskDate(2).text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtRemark.text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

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

   sServiceName = "A1_ApprYearlyTransferMoney"
   sStage = "D"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_ID", mTransferID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   
   If Not Trim$(txtRemark.text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   CancelApprData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprData")
   Err.Raise gErrhandler.LastErrNo, "CancelApprData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   Dim strTmp As String
   Dim i As Long
   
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
   
   For i = 0 To 1
      If cboExpName(i).text = "" Then
         Call GetResMsg(0, GetMsg(Require_Data_Combo, lblExp(i).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         With cboExpName(i)
           If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      Else
         cboExpName(i).tag = mCAExpense(cboExpName(i).listindex, EXP_COL.C_EXP_ID) 'mClsExpense.EXP_ID(cboExpName(0).value)
      End If
   Next i
   
'   If cboExpName(1).text = "" Then
'      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblExp(1).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If cboExpName(1).Visible And cboExpName(1).Enabled Then
'         cboExpName(1).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   Else
'      cboExpName(1).tag = mClsExpense.EXP_ID(cboExpName(1).value)
'   End If
   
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

   If Trim$(txtDocNo.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(1).text, lblDate(1).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not AccValidate_Date_Compare(mskDate(1).text, mskDate(0).text, lblDate(1).Caption, lblDate(0).Caption, DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If Not AccValidate_Date(mskDate(2).text, lblDate(2).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(2).Visible And mskDate(2).Enabled Then
         mskDate(2).SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not AccValidate_Date_Compare(mskDate(2).text, mskDate(1).text, lblDate(2).Caption, lblDate(1).Caption, DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskDate(2).Visible And mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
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

   Dim lstIndex As Long
   Dim expId As String
   Dim oAmount As String
   
   lstIndex = cboExpName(Index).listindex
   expId = mCAExpense(lstIndex + 1, EXP_COL.C_EXP_ID)

   If cboExpName(Index).listindex < 0 Then
      txtBFAmt(Index).text = ""
      txtCfAmt(Index).text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdateYearlyExpAmount(cboBudgetYear.text, expId, oAmount) Then
      GoTo BEFORE_EXIT
   End If
   
   mCAExpense(lstIndex + 1, EXP_COL.C_BUDGET_AMT) = oAmount
   txtBFAmt(Index).text = oAmount
   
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

   If (Len(cboExpName(0).text) > 0) Then
      txtCfAmt(0).text = Val(UnFormat_Number(txtBFAmt(0).text)) - Val(UnFormat_Number(txtTransferAmt.text))
   End If
   If (Len(cboExpName(1).text) > 0) Then
      txtCfAmt(1).text = Val(UnFormat_Number(txtBFAmt(1).text)) + Val(UnFormat_Number(txtTransferAmt.text))
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnTransferAmtChange")
   Err.Raise gErrhandler.LastErrNo, "OnTransferAmtChange", gErrhandler.LastErrMsg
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
   mLock.Init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCOrg = New clsOrg
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdApprTrans.tag = "APPROVE"
   cmdCancelAppr.tag = "C_APPROVE"
   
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCOrg = Nothing
   Set mCAExpense = Nothing
   Set mLock = Nothing
   Set frmACCS138 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
      " จำนวนเงิน " & txtTransferAmt.text & " บาท "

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
   Dim frmSrh As frmACCS138s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmSrh = New frmACCS138s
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
