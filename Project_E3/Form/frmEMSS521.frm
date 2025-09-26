VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS521 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7470
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   9165
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7470
   ScaleWidth      =   9165
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   2115
      Left            =   90
      TabIndex        =   27
      Top             =   -30
      Width           =   8895
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7530
         TabIndex        =   9
         Top             =   660
         Width           =   1230
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   7530
         TabIndex        =   8
         Top             =   210
         Width           =   1230
      End
      Begin VB.CommandButton cmdIn_id 
         Caption         =   "..."
         Height          =   315
         Left            =   3300
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton cmdRentGroup 
         Caption         =   "..."
         Height          =   315
         Left            =   3300
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1665
         Width           =   375
      End
      Begin VB.CommandButton cmdOrgId_To 
         Caption         =   "..."
         Height          =   315
         Left            =   3300
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   960
         Width           =   375
      End
      Begin VB.CommandButton cmdOrgId_From 
         Caption         =   "..."
         Height          =   315
         Left            =   3300
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   600
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3720
         TabIndex        =   28
         Top             =   600
         Width           =   2805
         _ExtentX        =   4948
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   315
         Left            =   2580
         TabIndex        =   0
         Top             =   600
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   3720
         TabIndex        =   30
         Top             =   960
         Width           =   2805
         _ExtentX        =   4948
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskOrgid_To 
         Height          =   315
         Left            =   2580
         TabIndex        =   2
         Top             =   960
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEngName 
         Height          =   315
         Left            =   3720
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1320
         Width           =   2805
         _ExtentX        =   4948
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
      Begin EMS.SmartTextBox txtEngId 
         Height          =   315
         Left            =   2580
         TabIndex        =   4
         Top             =   1320
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtRentName 
         Height          =   315
         Left            =   3720
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1665
         Width           =   2805
         _ExtentX        =   4948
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
      Begin EMS.SmartTextBox txtRentCode 
         Height          =   315
         Left            =   2580
         TabIndex        =   6
         Top             =   1665
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2580
         TabIndex        =   35
         Top             =   240
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtPeriod 
         Height          =   315
         Left            =   3930
         TabIndex        =   41
         Top             =   240
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblPeriod 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ครั้งที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3420
         TabIndex        =   42
         Top             =   270
         Width           =   375
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   5715
         TabIndex        =   37
         Top             =   270
         Width           =   45
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1215
         TabIndex        =   36
         Top             =   270
         Width           =   1305
      End
      Begin VB.Label lblEngId 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   1320
         TabIndex        =   34
         Top             =   1350
         Width           =   1200
      End
      Begin VB.Label lblRentGroup 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสกลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1035
         TabIndex        =   33
         Top             =   1710
         Width           =   1485
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   825
         TabIndex        =   24
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   825
         TabIndex        =   29
         Top             =   600
         Width           =   1695
      End
   End
   Begin VB.CheckBox chkAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      Height          =   255
      Left            =   510
      TabIndex        =   14
      Top             =   2130
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1725
      Left            =   120
      TabIndex        =   13
      Top             =   5280
      Width           =   8895
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   360
         Left            =   1050
         TabIndex        =   23
         Top             =   1230
         Width           =   7725
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   2670
            Picture         =   "frmEMSS521.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   45
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCancelRemark 
            Height          =   315
            Left            =   4275
            TabIndex        =   25
            Top             =   45
            Width           =   3300
            _ExtentX        =   5821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   1560
            TabIndex        =   44
            Top             =   45
            Width           =   1050
            _ExtentX        =   1852
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblCancelDate 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ยกเลิกอนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   45
            Top             =   90
            Width           =   1245
         End
         Begin VB.Label lblCancelRemark 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลยกเลิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3240
            TabIndex        =   26
            Top             =   90
            Width           =   960
         End
      End
      Begin EMS.SmartTextBox txtBudgetRepair 
         Height          =   315
         Left            =   2610
         TabIndex        =   18
         Top             =   900
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtORG 
         Height          =   315
         Left            =   3690
         TabIndex        =   19
         Top             =   540
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.CommandButton cmdORG 
         Caption         =   "..."
         Height          =   300
         Left            =   3330
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   540
         Width           =   300
      End
      Begin MSMask.MaskEdBox mskORG 
         Height          =   315
         Left            =   2610
         TabIndex        =   17
         Top             =   540
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBudgetPart 
         Height          =   315
         Left            =   7050
         TabIndex        =   20
         Top             =   900
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtEcoLife 
         Height          =   315
         Left            =   2610
         TabIndex        =   38
         Top             =   150
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   3420
         TabIndex        =   40
         Top             =   180
         Width           =   105
      End
      Begin VB.Label lblEcoLife 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดอายุการใช้งานมาตรฐานใหม่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   90
         TabIndex        =   39
         Top             =   180
         Width           =   2475
      End
      Begin VB.Label lblBudgetPart 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "งบประมาณค่าอะไหล่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5520
         TabIndex        =   22
         Top             =   960
         Width           =   1395
      End
      Begin VB.Label lblBudgetRepair 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "งบประมาณค่าจ้างซ่อม"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   1065
         TabIndex        =   21
         Top             =   960
         Width           =   1485
      End
      Begin VB.Label lblORG 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลที่ซ่อม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   855
         TabIndex        =   16
         Top             =   540
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยันการอนุมัติ"
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   7035
      Width           =   2160
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7785
      TabIndex        =   12
      Top             =   7035
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2820
      Left            =   120
      TabIndex        =   10
      Top             =   2430
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   4974
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS521.frx":0700
      FormatStyle(2)  =   "frmEMSS521.frx":085C
      FormatStyle(3)  =   "frmEMSS521.frx":090C
      FormatStyle(4)  =   "frmEMSS521.frx":09C0
      FormatStyle(5)  =   "frmEMSS521.frx":0A98
      FormatStyle(6)  =   "frmEMSS521.frx":0B50
      FormatStyle(7)  =   "frmEMSS521.frx":0C30
      ImageCount      =   0
      PrinterProperties=   "frmEMSS521.frx":0C50
   End
End
Attribute VB_Name = "frmEMSS521"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS521"
Private Const SCREEN_ID = "EMSS521"
Private TITLE_NAME As String

Private iCase As Integer
Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArray_EquipStatus As CgrdArray
Private mCArray_EquipIndicator As CgrdArray
Private YEAR As String
Private Num As String
Private StatusYear As String
Private ID As String
Private ORG_ID As String
Private FlagORG As Boolean
Private txtCmdApp As String
Private Const CONST_COL_COUNT = 25

Private Enum col
   Check = 0
   FLAG_YEARLY
   EQ_ORDER
   DOH_NO
   STATUS_DESC
   EQ_MAKE_MODEL
   OWNER_ORG_NAME
  
  'Hide
   MAJOR_ID
   DOH_ID
   Status
   EQ_MAKE_CODE
   EQ_MAKE_NAME
   EQ_MODEL_CODE
   EQ_MODEL_NAME
   OWNER_ORG_FULLCODE
   REPAIR_ORG_FULLCODE
   REPAIR_ORG_NAME
   EST_REPAIR_EXPENSE
   EST_PART_EXPENSE
   BUDGET_REPAIR
   BUDGET_PART
   APPROVE_DATE
   cancel_date
   CANCEL_REMARK
   OWNER_ORG_ID
End Enum

Public Property Let setTitle(s As String)
   TITLE_NAME = s
End Property

Public Property Let setCase(i As Integer)
   iCase = i
End Property

Public Property Let setBudgetYear(pData As String)
   YEAR = pData
End Property

Public Property Let setPeriod(pData As String)
   Num = pData
End Property

Public Property Let setPlanApprID(pData As String)
   ID = pData
End Property

'==================================== SUB PROGRAM ==============================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความสำคัญ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ต้นสังกัด", 4, jgexAlignLeft)

   m_TotalWidth = 18

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   mskOrgid_from.Text = gConstOrgFormat
   mskOrgid_To.Text = gConstOrgFormat
   txtOrgName_From.Text = ""
   txtOrgName_To.Text = ""
   txtEngId.Text = ""
   txtEngName.Text = ""
   txtRentCode.Text = ""
   txtRentName.Text = ""
   chkAll.value = 0
'   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtEcoLife.Text = ""
   mskORG.Text = gConstOrgFormat
   txtORG.Text = ""
   txtBudgetRepair.Text = ""
   txtBudgetPart.Text = ""
   txtCancelRemark.Text = ""
   
   mCArray.Clear
   mCGridEX.Rebind

   mLock.UnlockUI
   mskOrgid_from.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function CDbl_EX(strTemp As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTemp) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTemp)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   err.Raise gErrhandler.LastErrNo, "CDbl_EX", gErrhandler.LastErrMsg
End Function

Private Function ValidateEng_id(ByRef txt As Control, ByRef txtName As Control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateRentGroup(ByRef txt As Control, ByRef txtName As Control, ByRef txtEquip As Control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateRentGroup = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataRent_id(txt.Text, sName, txtEquip.Text) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_BeforeSave() As Boolean
On Error GoTo ErrHandle
Dim i As Integer
Dim flag As Boolean
   ValidateData_BeforeSave = False

   flag = False
   If mCArray.ItemCount > 0 Then
      For i = 1 To mCArray.ItemCount
'         grdData.row = i
'         If grdData.value(1) <> "0" Then
'            flag = True
'         End If

         If mCArray.data(i, col.Check) <> "0" Then
            flag = True
         End If
         
      Next i
      If flag = False Then
         Call GetResMsg(0, "กรุณาระบุรายการอย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Else
      Call GetResMsg(0, "กรุณาค้นหารายการก่อน " & txtCmdApp, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdSearch.enabled Then cmdSearch.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If iCase <> 1 Then
   
      If iCase <> 4 Then
'         If Not Validate_Date_MaskEd(mskDate(0), lblDate.Caption, True) Then
'            mLock.UnlockUI
'            If mskDate(0).enabled Then mskDate(0).SetFocus
'            GoTo BEFORE_EXIT
'         End If
      End If
      
      If txtEcoLife.Visible And txtEcoLife.enabled Then
         If Trim$(txtEcoLife.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblEcoLife.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEcoLife.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      If mskORG.Text <> gConstOrgFormat Then
         If Right$(mskORG.Text, 2) = "__" Then mskORG.Text = mID$(mskORG.Text, 1, 3) & "-00"
         If Not Validate_Org(mskORG, , lblORG.Caption) Then mLock.UnlockUI: mskORG.SetFocus: GoTo BEFORE_EXIT
         FlagORG = True
         If Not LoadDataOrg(mskORG, txtORG, lblORG.Caption) Then mLock.UnlockUI: mskORG.SetFocus: GoTo BEFORE_EXIT
      End If
         
      If iCase = 4 Then
'         If Not Validate_Date_MaskEd(mskDate(1), lblDate.Caption, True) Then
'            mLock.UnlockUI
'            If mskDate(1).enabled Then mskDate(1).SetFocus
'            GoTo BEFORE_EXIT
'         End If
      End If
      
   End If

   ValidateData_BeforeSave = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_BeforeSave")
   err.Raise gErrhandler.LastErrNo, "Validate_MskDoh_id", gErrhandler.LastErrMsg
End Function

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle

   VAlidateData = False
   
   Dim ENG_ID As String
   Dim ORG_ID_FROM As String
   Dim ORG_ID_TO As String
   Dim RENT_ID As String
   
   ENG_ID = Trim$(txtEngId.Text)
   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)
   RENT_ID = Trim$(txtRentCode.Text)
   
   '******************ENG_ID***************'
   If ENG_ID <> "" Then
      If Not ValidateEng_id(txtEngId, txtEngName, lblEngId.Caption) Then GoTo BEFORE_EXIT
   End If
   
   '******************RENT_GROUP***************'
   If RENT_ID <> "" Then
      If Not ValidateRentGroup(txtRentCode, txtRentName, txtEngId, "กลุ่มเครื่องจักรกล") Then: GoTo BEFORE_EXIT
   End If
   
   '******************ORG_ID***************'
   If ORG_ID_FROM <> gConstOrgFormat Then
      If Right$(mskOrgid_from.Text, 2) = "__" Then mskOrgid_from.Text = mID$(mskOrgid_from.Text, 1, 3) & "-00"
      If Not Validate_Org(mskOrgid_from, , lblOrgId.Caption & "เริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, lblOrgId.Caption & "เริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If
   If ORG_ID_TO <> gConstOrgFormat Then
      If Right$(mskOrgid_To.Text, 2) = "__" Then mskOrgid_To.Text = mID$(mskOrgid_To.Text, 1, 3) & "-00"
      If Not Validate_Org(mskOrgid_To, , lblOrgId.Caption & "สิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, lblOrgId.Caption & "สิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If ORG_ID_FROM = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOrgId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrgid_from.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(Replace$(ORG_ID_FROM, "-", "")) > val(Replace$(ORG_ID_TO, "-", "")) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOrgId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrgid_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   VAlidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sChek As String
   Dim sID As String
   Dim sType As String

   LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblEngId.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRent_id(ByRef sRentID As String, sRentName As String, sEquip_ID) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sEng_id As String
   Dim sRent_group As String
   Dim sStatus As String
   Dim sOk As String
   Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRent_id = False

   sEng_id = Trim$(sEquip_ID)
   sRent_group = Trim$(sRentID)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   sRentName = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   
   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function

Private Sub MycmdOrg_idClick(ByRef txt As Control, ByRef txtName As Control)
On Error GoTo ErrHandle

'   Dim Frm As frmEMSS138
   Dim frm As frmEMSS815
   Dim sData As String

'   Set Frm = New frmEMSS138
   Set frm = New frmEMSS815
   frm.gService_Type = gOrgLevel.Department
   frm.gAMPHUR_LEVEL = "Y"
   Load frm
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gOrg_Code & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gOrg_Name
      
      If FlagORG Then
         ORG_ID = frm.gOrg_ID
      End If
      
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As Control, ByRef txtName As Control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   
   LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = mID(sDataOrg, 1, 3)
   aData(1) = mID(sDataOrg, 4, 2)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   If FlagORG Then
      ORG_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   End If

   txtName.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function LoadData(Optional flagLoad As Integer = 0) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   Dim EQ_Type As String
   Dim RentGroup As String
   Dim ORG_From As String
   Dim ORG_To As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_MAJOR_ID As String
   Dim out_FLAG_YEARLY As String
   Dim out_EQ_ORDER As String
   Dim out_DOH_ID As String
   Dim out_doh_no As String
   Dim out_status As String
   Dim out_STATUS_DESC As String
   Dim out_EQ_MAKE_CODE As String
   Dim out_EQ_MAKE_NAME As String
   Dim out_EQ_MODEL_CODE As String
   Dim out_EQ_MODEL_NAME As String
   Dim out_OWNER_ORG_FULLCODE As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_REPAIR_ORG_FULLCODE As String
   Dim out_REPAIR_ORG_NAME As String
   Dim out_EST_REPAIR_EXPENSE As String
   Dim out_EST_PART_EXPENSE As String
   Dim out_BUDGET_REPAIR As String
   Dim out_BUDGET_PART As String
   Dim out_APPROVE_DATE As String
   Dim out_CANCEL_DATE As String
   Dim out_CANCEL_REMARK As String
   Dim out_OWNER_ORG_ID As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_MAJOR_ID As Long
   Dim lng_FLAG_YEARLY As Long
   Dim lng_EQ_ORDER As Long
   Dim lng_DOH_ID As Long
   Dim lng_doh_no As Long
   Dim lng_STATUS As Long
   Dim lng_STATUS_DESC As Long
   Dim lng_EQ_MAKE_CODE As Long
   Dim lng_EQ_MAKE_NAME As Long
   Dim lng_EQ_MODEL_CODE As Long
   Dim lng_EQ_MODEL_NAME As Long
   Dim lng_OWNER_ORG_FULLCODE As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_REPAIR_ORG_FULLCODE As Long
   Dim lng_REPAIR_ORG_NAME As Long
   Dim lng_EST_REPAIR_EXPENSE As Long
   Dim lng_EST_PART_EXPENSE As Long
   Dim lng_BUDGET_REPAIR As Long
   Dim lng_BUDGET_PART As Long
   Dim lng_APPROVE_DATE As Long
   Dim lng_CANCEL_DATE As Long
   Dim lng_CANCEL_REMARK As Long
   Dim lng_OWNER_ORG_ID As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   EQ_Type = Trim$(txtEngId.Text)
   RentGroup = Trim$(txtRentCode.Text)

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
      ORG_From = Format_Org(Trim$(mskOrgid_from.Text), False)
   End If
   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
      ORG_To = Format_Org(Trim$(mskOrgid_To.Text), False)
   End If

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CHANGE_TO_STATUS", StatusYear) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "FROM_EQ_TYPE_CODE", EQ_Type) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "TO_EQ_TYPE_CODE", EQ_Type_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_RENT_GROUP_CODE", RentGroup) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "TO_RENT_GROUP_CODE", RentGroup_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", ORG_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", ORG_To) Then GoTo BEFORE_EXIT
   

   If Not modUtil.CallService(gSASc, "E5_LstPlanRepairEq", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If flagLoad = 0 Then
      If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   out_MAJOR_ID = SASDGetValue(gSASc, rcode, "MAJOR_ID")
   out_FLAG_YEARLY = SASDGetValue(gSASc, rcode, "FLAG_YEARLY")
   out_EQ_ORDER = SASDGetValue(gSASc, rcode, "EQ_ORDER")
   out_DOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_status = SASDGetValue(gSASc, rcode, "STATUS")
   out_STATUS_DESC = SASDGetValue(gSASc, rcode, "STATUS_DESC")
   out_EQ_MAKE_CODE = SASDGetValue(gSASc, rcode, "EQ_MAKE_CODE")
   out_EQ_MAKE_NAME = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   out_EQ_MODEL_CODE = SASDGetValue(gSASc, rcode, "EQ_MODEL_CODE")
   out_EQ_MODEL_NAME = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
   out_OWNER_ORG_FULLCODE = SASDGetValue(gSASc, rcode, "OWNER_ORG_FULLCODE")
   out_OWNER_ORG_NAME = SASDGetValue(gSASc, rcode, "OWNER_ORG_NAME")
   out_REPAIR_ORG_FULLCODE = SASDGetValue(gSASc, rcode, "REPAIR_ORG_FULLCODE")
   out_REPAIR_ORG_NAME = SASDGetValue(gSASc, rcode, "REPAIR_ORG_NAME")
   out_EST_REPAIR_EXPENSE = SASDGetValue(gSASc, rcode, "EST_REPAIR_EXPENSE")
   out_EST_PART_EXPENSE = SASDGetValue(gSASc, rcode, "EST_PART_EXPENSE")
   out_BUDGET_REPAIR = SASDGetValue(gSASc, rcode, "BUDGET_REPAIR")
   out_BUDGET_PART = SASDGetValue(gSASc, rcode, "BUDGET_PART")
   out_APPROVE_DATE = SASDGetValue(gSASc, rcode, "APPROVE_DATE")
   out_CANCEL_DATE = SASDGetValue(gSASc, rcode, "CANCEL_DATE")
   out_CANCEL_REMARK = SASDGetValue(gSASc, rcode, "CANCEL_REMARK")
   out_OWNER_ORG_ID = SASDGetValue(gSASc, rcode, "OWNER_ORG_ID")
   RowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))

   lng_MAJOR_ID = 1
   lng_FLAG_YEARLY = 1
   lng_EQ_ORDER = 1
   lng_DOH_ID = 1
   lng_doh_no = 1
   lng_STATUS = 1
   lng_STATUS_DESC = 1
   lng_EQ_MAKE_CODE = 1
   lng_EQ_MAKE_NAME = 1
   lng_EQ_MODEL_CODE = 1
   lng_EQ_MODEL_NAME = 1
   lng_OWNER_ORG_FULLCODE = 1
   lng_OWNER_ORG_NAME = 1
   lng_REPAIR_ORG_FULLCODE = 1
   lng_REPAIR_ORG_NAME = 1
   lng_EST_REPAIR_EXPENSE = 1
   lng_EST_PART_EXPENSE = 1
   lng_BUDGET_REPAIR = 1
   lng_BUDGET_PART = 1
   lng_APPROVE_DATE = 1
   lng_CANCEL_DATE = 1
   lng_CANCEL_REMARK = 1
   lng_OWNER_ORG_ID = 1

   For i = 0 To RowCount - 1
      pData(col.Check) = 0
      pData(col.FLAG_YEARLY) = Trim$(GetParam(out_FLAG_YEARLY, lng_FLAG_YEARLY, blnEOF))
      pData(col.Status) = Trim$(GetParam(out_status, lng_STATUS, blnEOF))
      pData(col.DOH_NO) = Format_Machine(GetParam(out_doh_no, lng_doh_no, blnEOF))
      pData(col.OWNER_ORG_NAME) = Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))
      pData(col.MAJOR_ID) = Trim$(GetParam(out_MAJOR_ID, lng_MAJOR_ID, blnEOF))
      pData(col.EQ_ORDER) = Trim$(GetParam(out_EQ_ORDER, lng_EQ_ORDER, blnEOF))
      pData(col.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      pData(col.STATUS_DESC) = Trim$(GetParam(out_STATUS_DESC, lng_STATUS_DESC, blnEOF))
      pData(col.EQ_MAKE_CODE) = Trim$(GetParam(out_EQ_MAKE_CODE, lng_EQ_MAKE_CODE, blnEOF))
      pData(col.EQ_MAKE_NAME) = Trim$(GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF))
      pData(col.EQ_MODEL_CODE) = Trim$(GetParam(out_EQ_MODEL_CODE, lng_EQ_MODEL_CODE, blnEOF))
      pData(col.EQ_MODEL_NAME) = Trim$(GetParam(out_EQ_MODEL_NAME, lng_EQ_MODEL_NAME, blnEOF))
      pData(col.OWNER_ORG_FULLCODE) = Trim$(GetParam(out_OWNER_ORG_FULLCODE, lng_OWNER_ORG_FULLCODE, blnEOF))
      pData(col.REPAIR_ORG_FULLCODE) = Trim$(GetParam(out_REPAIR_ORG_FULLCODE, lng_REPAIR_ORG_FULLCODE, blnEOF))
      pData(col.REPAIR_ORG_NAME) = Trim$(GetParam(out_REPAIR_ORG_NAME, lng_REPAIR_ORG_NAME, blnEOF))
      pData(col.EST_REPAIR_EXPENSE) = Trim$(GetParam(out_EST_REPAIR_EXPENSE, lng_EST_REPAIR_EXPENSE, blnEOF))
      pData(col.EST_PART_EXPENSE) = Trim$(GetParam(out_EST_PART_EXPENSE, lng_EST_PART_EXPENSE, blnEOF))
      pData(col.BUDGET_REPAIR) = Trim$(GetParam(out_BUDGET_REPAIR, lng_BUDGET_REPAIR, blnEOF))
      pData(col.BUDGET_PART) = Trim$(GetParam(out_BUDGET_PART, lng_BUDGET_PART, blnEOF))
      pData(col.APPROVE_DATE) = modDate.ThaiDate(Trim$(GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF)))
      pData(col.cancel_date) = modDate.ThaiDate(Trim$(GetParam(out_CANCEL_DATE, lng_CANCEL_DATE, blnEOF)))
      pData(col.CANCEL_REMARK) = Trim$(GetParam(out_CANCEL_REMARK, lng_CANCEL_REMARK, blnEOF))
      pData(col.OWNER_ORG_ID) = Trim$(GetParam(out_OWNER_ORG_ID, lng_OWNER_ORG_ID, blnEOF))

      If pData(col.FLAG_YEARLY) = FLAG_Y Then
         pData(col.FLAG_YEARLY) = FLAG_Y_NAME
      ElseIf pData(col.FLAG_YEARLY) = FLAG_N Then
         pData(col.FLAG_YEARLY) = FLAG_N_NAME
      End If

      pData(col.EQ_MAKE_MODEL) = pData(col.EQ_MAKE_NAME) & "/" & pData(col.EQ_MODEL_NAME)

      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim BudgetYear As String
   Dim FlagYearly As String
   Dim ApproveDate As String
   Dim IncreaseAge As String
   Dim ORG_ID_Repair As String
   Dim FlagOwnerRepair As String
   Dim BudgetRepair As String
   Dim BudgetPart As String
   Dim CancelDate As String
   Dim CancelRemark As String
   Dim Cnt As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim blnEOF As Boolean
  
   SaveData = False
   
   Cnt = 0

   BudgetYear = Trim$(txtBudgetYear.Text)
   
   If mCArray(1, col.FLAG_YEARLY) = FLAG_Y_NAME Then
      FlagYearly = FLAG_Y
   ElseIf mCArray(1, col.FLAG_YEARLY) = FLAG_N_NAME Then
      FlagYearly = FLAG_N
   End If
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", BudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", FlagYearly) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", StatusYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", ID) Then GoTo BEFORE_EXIT
   
   Cnt = 0
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, col.Check) <> "0" Then
         Cnt = Cnt + 1
         If Not SASDAddVar_Array(gSASc, pSASD, "MAJOR_ID", mCArray.data(i, col.MAJOR_ID), Cnt) Then GoTo BEFORE_EXIT
      End If
   Next i
      
   If Trim$(mskORG.Text) <> gConstOrgFormat Then
      Cnt = 0
      ORG_ID_Repair = ORG_ID
      For i = 1 To mCArray.ItemCount
         If mCArray.data(i, col.Check) <> "0" Then
            Cnt = Cnt + 1
            If Not SASDAddVar_Array(gSASc, pSASD, "MAJOR_ID", mCArray.data(i, col.MAJOR_ID), Cnt) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "ORG_ID_REPAIR", ORG_ID_Repair, Cnt) Then GoTo BEFORE_EXIT
         End If
      Next i
   
      FlagOwnerRepair = "N"
         
   Else
      Cnt = 0
      For i = 1 To mCArray.ItemCount
         If mCArray.data(i, col.Check) <> "0" Then
            Cnt = Cnt + 1
            ORG_ID_Repair = mCArray.data(i, col.OWNER_ORG_ID)
            If Not SASDAddVar_Array(gSASc, pSASD, "MAJOR_ID", mCArray.data(i, col.MAJOR_ID), Cnt) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "ORG_ID_REPAIR", ORG_ID_Repair, Cnt) Then GoTo BEFORE_EXIT
         End If
      Next i
      
      FlagOwnerRepair = "Y"
         
   End If
   
   If iCase <> 1 Then
   
'      ApproveDate = DateDMY2YMD(mskDate(0).Text)
      IncreaseAge = Trim$(txtEcoLife.Text)
   
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", ApproveDate) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "INCREASE_AGE", IncreaseAge) Then GoTo BEFORE_EXIT
   
'      If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", Cnt) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "FLAG_OWNER_REPAIR", FlagOwnerRepair) Then GoTo BEFORE_EXIT
      
      BudgetRepair = CDbl_EX(txtBudgetRepair.Text)
      BudgetPart = CDbl_EX(txtBudgetPart.Text)
      
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_REPAIR", BudgetRepair) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_PART", BudgetPart) Then GoTo BEFORE_EXIT
      
      If iCase = 4 Then
      
         If Trim$(mskDate(1).Text) <> gConstMskDate Then
            CancelDate = DateDMY2YMD(mskDate(1).Text)
         End If
   
         CancelRemark = Trim$(txtCancelRemark.Text)
   
         If Not SASDAddVar(gSASc, pSASD, "CANCEL_DATE", CancelDate) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "CANCEL_REMARK", CancelRemark) Then GoTo BEFORE_EXIT
      
      End If
   
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", Cnt) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E5_ConfApprovePlan", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   If TITLE_NAME = "" Then
      TITLE_NAME = "อนุมัติเครื่องจักรกล"
   End If
   
   txtBudgetYear.Text = YEAR
   txtPeriod.Text = Num

   Select Case iCase
      Case 1: StatusYear = "W"
      Case 2: StatusYear = "A"
      Case 3: StatusYear = "D"
      Case 4: StatusYear = "X"
   End Select
   
   If iCase = 1 Then
      Frame1.Visible = False
      grdData.Height = 4560
   ElseIf iCase = 4 Then
      Frame1.Visible = True
      Frame2.Visible = True
      grdData.Height = 2820
      
      If iCase = 4 Then
'         mskDate(0).enabled = False
'         cmdDate(0).enabled = False
'         lblDate.ForeColor = &H80000009
         lblEcoLife.ForeColor = &H80000009
         txtEcoLife.enabled = False
         mskORG.enabled = False
         cmdORG.enabled = False
         txtBudgetRepair.enabled = False
         txtBudgetPart.enabled = False
      End If
   Else
      Frame1.Visible = True
      Frame2.Visible = False
      grdData.Height = 2820
      
      If iCase = 3 Then
         mskORG.Visible = False
         cmdORG.Visible = False
         txtORG.Visible = False
         txtBudgetRepair.Visible = False
         txtBudgetPart.Visible = False
         lblEcoLife.Visible = False
         txtEcoLife.Visible = False
         lblData(3).Visible = False
         mskORG.Visible = False
         cmdORG.Visible = False
         lblORG.Visible = False
         lblBudgetRepair(1).Visible = False
         lblBudgetPart.Visible = False
      End If
   
   End If

   Dim i As Integer
   For i = 1 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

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

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   If iCase = 1 Then
      txtCmdApp = "ยืนยันการรออนุมัติ"
   ElseIf iCase = 2 Then
      txtCmdApp = "ยืนยันการอนุมัติ"
   ElseIf iCase = 3 Then
      txtCmdApp = "ยืนยันการไม่อนุมัติ"
   ElseIf iCase = 4 Then
      txtCmdApp = "ยืนยันการยกเลิกอนุมัติ"
   End If
   cmdApprove.Caption = txtCmdApp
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
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS521 = Nothing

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

'======================================= BUTTON ================================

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

   Screen.MousePointer = vbHourglass
   
   If Not VAlidateData Then
      mCArray.Clear
      mCGridEX.Rebind
      GoTo BEFORE_EXIT:
   End If
   
   If Not LoadData(0) Then
      mCArray.Clear
      mCGridEX.Rebind
   Else
      mLock.UnlockUI
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass

   If Not ValidateData_BeforeSave Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   mLock.UnlockUI
   Screen.MousePointer = vbDefault
   
''''''''''SEARCH
   If Not VAlidateData Then
      mCArray.Clear
      mCGridEX.Rebind
      GoTo BEFORE_EXIT:
   End If
   
   Call ClearField
   
   If Not LoadData(1) Then
      mCArray.Clear
      mCGridEX.Rebind
   Else
      mLock.UnlockUI
      grdData.SetFocus
   End If
   chkAll.value = 0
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

'======================================= LOOKUP ================================

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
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



Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
Dim i As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If
'   If mCArray.ItemCount > 0 Then
'      For i = 1 To mCArray.ItemCount
'         If mCArray.Data(i, col.Check) = "0" Then
'            chkAll.value = vbUnchecked
'            mCGridEX.Rebind
'            GoTo BEFORE_EXIT
'         End If
'      Next i
'   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckGrid()
On Error Resume Next
Dim i As Long
Dim lSum As Long
   
   For i = 1 To grdData.ItemCount
     If i = grdData.RowIndex(grdData.row) Then
          If val(grdData.value(col.Check + 1)) <> 0 Then
             lSum = lSum + 1
          End If
     Else
         If val(mCArray.data(i, col.Check)) <> 0 Then
            lSum = lSum + 1
         End If
     End If
   Next
   
   chkAll.tag = "*"
   If lSum = grdData.ItemCount Then
      chkAll.value = 1
   Else
      chkAll.value = 0
   End If
   chkAll.tag = ""
End Sub

Private Sub grdData_Change()
   On Error Resume Next
   Call CheckGrid
End Sub

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_from_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_from = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      FlagORG = False
      
      If Not Validate_Org(mskOrgid_from, , "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   FlagORG = False
   Call MycmdOrg_idClick(mskOrgid_from, txtOrgName_From)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_Change()
On Error GoTo ErrHandle

   txtOrgName_To.Text = ""
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      FlagORG = False
      
      If Not Validate_Org(mskOrgid_To, , "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   FlagORG = False
   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_Change()
On Error GoTo ErrHandle

   txtORG.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskORG.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskORG)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskORG = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      FlagORG = True
      
      If Not Validate_Org(mskORG, , lblORG.Caption) Then mLock.UnlockUI: mskORG.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskORG, txtORG, lblORG.Caption) Then mLock.UnlockUI: mskORG.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   FlagORG = True
   Call MycmdOrg_idClick(mskORG, txtORG)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdORG_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_Change()
On Error GoTo ErrHandle

   txtEngName.Text = ""
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId, txtEngName, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtEngId.Text = frm.gId
         txtEngName.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_Change()
On Error GoTo ErrHandle

   txtRentName.Text = ""
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRentCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtRentCode.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateEng_id(txtEngId, txtEngName, "รหัสเครื่องจักรกลเริ่มต้น") Then
         txtRentCode.Text = ""
         txtRentName.Text = ""
         GoTo BEFORE_EXIT
      End If
      If Not ValidateRentGroup(txtRentCode, txtRentName, txtEngId, "กลุ่มเครื่องจักรกลเริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sData As String
   Dim frm As frmEMSS228
   Set frm = New frmEMSS228
   
   If Not ValidateEng_id(txtEngId, txtEngName, "รหัสเครื่องจักรกลเริ่มต้น") Then
      txtRentCode.Text = ""
      txtRentName.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   frm.EQ_TYPE_CODE = Trim$(txtEngId.Text)
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtRentCode.Text = frm.RENT_GROUP_CODE
         txtRentName.Text = frm.RENT_GROUP_NAME
         If Not ValidateRentGroup(txtRentCode, txtRentName, txtEngId, "กลุ่มเครื่องจักรกล") Then: GoTo BEFORE_EXIT
      End If
   End If
   
   mLock.UnlockUI: If txtRentCode.enabled Then txtRentCode.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= EVENT CHECKBOX ================================

Private Sub chkAll_Click()
On Error Resume Next
   If chkAll.tag = "*" Then Exit Sub
   If chkAll.value Then
      Call ListCheckBox(-1)
   Else
      Call ListCheckBox(0)
   End If
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error Resume Next
Dim i As Long
  For i = 1 To mCArray.ItemCount
      mCArray.data(i, col.Check) = mCase
  Next
  mCGridEX.Rebind
End Sub

'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Dim row As Integer
'   Dim i As Integer
'   Dim j As Integer
'
'   row = grdData.row
'   For i = 0 To grdData.RowCount
'      mCArray.Data(i, col.Check) = chkAll.value
'   Next i
'   mCGridEX.Rebind
'   If row > grdData.RowCount Then row = row - 1
'   DoEvents
'   grdData.row = row
'
'   mLock.UnlockUI
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
