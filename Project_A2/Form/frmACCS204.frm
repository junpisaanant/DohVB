VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS204 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7485
   ClientLeft      =   60
   ClientTop       =   240
   ClientWidth     =   12165
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7485
   ScaleWidth      =   12165
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   50
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6720
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1455
         Left            =   240
         TabIndex        =   30
         Top             =   4710
         Width           =   11205
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9690
            TabIndex        =   47
            Top             =   990
            Width           =   1395
         End
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9690
            TabIndex        =   46
            Top             =   570
            Width           =   1395
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9690
            TabIndex        =   45
            Top             =   150
            Width           =   1395
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Left            =   6180
            TabIndex        =   32
            Top             =   600
            Width           =   2925
            _ExtentX        =   5159
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.ComboSelect cboOfficer 
            Height          =   315
            Left            =   6180
            TabIndex        =   44
            Top             =   210
            Width           =   2925
            _ExtentX        =   5159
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
         Begin EMS.SmartTextBox txtDebit 
            Height          =   315
            Left            =   1470
            TabIndex        =   41
            Top             =   990
            Width           =   2055
            _ExtentX        =   3625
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   3990
            Style           =   1  'Graphical
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   217
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1470
            TabIndex        =   35
            Top             =   600
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtPeriod 
            Height          =   315
            Left            =   1470
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   210
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   2850
            TabIndex        =   37
            Top             =   217
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdSaveList 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   9690
            TabIndex        =   48
            Top             =   570
            Width           =   1395
         End
         Begin VB.CommandButton cmdCancelList 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9690
            TabIndex        =   49
            Top             =   990
            Width           =   1395
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4980
            TabIndex        =   40
            Top             =   660
            Width           =   1140
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5400
            TabIndex        =   43
            Top             =   270
            Width           =   735
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   3600
            TabIndex        =   42
            Top             =   1050
            Width           =   285
         End
         Begin VB.Label lblDebit 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วงเงินงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   210
            TabIndex        =   39
            Top             =   1050
            Width           =   1200
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2310
            TabIndex        =   36
            Top             =   270
            Width           =   480
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เอกสารอ้างอิงเลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   34
            Top             =   660
            Width           =   1290
         End
         Begin VB.Label lblPeriod 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งวดที่ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1020
            TabIndex        =   31
            Top             =   270
            Width           =   420
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3435
         Left            =   240
         TabIndex        =   10
         Top             =   1260
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   6059
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS204.frx":0000
         FormatStyle(2)  =   "frmACCS204.frx":015C
         FormatStyle(3)  =   "frmACCS204.frx":020C
         FormatStyle(4)  =   "frmACCS204.frx":02C0
         FormatStyle(5)  =   "frmACCS204.frx":0398
         FormatStyle(6)  =   "frmACCS204.frx":0450
         FormatStyle(7)  =   "frmACCS204.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS204.frx":0550
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1035
         Left            =   240
         TabIndex        =   16
         Top             =   180
         Width           =   11205
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1620
            TabIndex        =   19
            Top             =   210
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   6090
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   210
            Width           =   4695
            _ExtentX        =   8281
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Left            =   5730
            TabIndex        =   22
            Top             =   210
            Width           =   345
         End
         Begin EMS.SmartTextBox txtRenter 
            Height          =   315
            Left            =   5040
            TabIndex        =   21
            Top             =   210
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.ComboBox cboRenter 
            Height          =   315
            Left            =   3390
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   210
            Width           =   1635
         End
         Begin EMS.SmartTextBox txtDebitAmt 
            Height          =   315
            Left            =   1620
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   600
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreditAmt 
            Height          =   315
            Left            =   5730
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   600
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtBalanceAmt 
            Height          =   315
            Left            =   8910
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   600
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblAmountTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยอดคงเหลือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8055
            TabIndex        =   28
            Top             =   660
            Width           =   840
         End
         Begin VB.Label lblCreditTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมวงเงินงบประมาณใช้ไป"
            Height          =   195
            Left            =   3810
            TabIndex        =   27
            Top             =   660
            Width           =   1875
         End
         Begin VB.Label lblDebitTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมวงเงินงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   24
            Top             =   660
            Width           =   1485
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   720
            TabIndex        =   23
            Top             =   270
            Width           =   870
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2970
            TabIndex        =   17
            Top             =   270
            Width           =   360
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   1
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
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
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   8
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   7
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   6
            Top             =   120
            Width           =   675
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   51
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS204"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS204"
Private Const SCREEN_ID = "ACCS204"
Private Const TITLE_NAME = "การบันทึกวงเงินงบประมาณค่าเช่า"

Private Const INSERT_OPTION = "I"
Private Const UPDATE_OPTION = "U"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode

Private m_DR_FNC_AMT_ID As String


Private Enum COL
   C_DR_PERIOD
   C_DR_REF_DOC_DATE
   C_DR_REF_DOC_NO
   C_DR_FNC_AMT
   C_CR_AMT
   C_BALANCE_AMT
   C_DR_D_REC_NAME
   C_DR_D_REC_POS
   C_INV_AMT
   C_DCC_AMT
   C_DR_FNC_AMT_D_ID
   C_DR_FNC_AMT_ID
   C_RENTER_CODE
   C_RENTER_TITLE_NAME
   C_RENTER_FIRST_NAME
   C_RENTER_LAST_NAME
   C_RENTER_ID
   C_BUDGET_YEAR
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum
Private bFromS251 As Boolean
Private mBudgetYear As String
Private bFromM201 As Boolean
Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property
Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property
Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property
'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   If bFromS251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   txtYear.DisableBackColor = &HFFFFFF
   txtYear.DisableForeColor = &H0&
   
   cboRenter.Enabled = False
   cboRenter.TabStop = False
   
   txtRenter.Enabled = True
   txtRenter.TabStop = True
   txtRenter.alignment = vbLeftJustify
   txtRenter.InputStyle = eNormal
   txtRenter.MaxLength = 5
   txtRenter.MaxValue = 0
   txtRenter.DisableBackColor = &HFFFFFF
   txtRenter.DisableForeColor = &H0&
   
   cmdRenter.TabStop = True
   
   txtRenterName.Enabled = False
   txtRenterName.TabStop = False
   txtRenterName.alignment = vbLeftJustify
   txtRenterName.InputStyle = eNormal
   txtRenterName.DisableBackColor = &HE0E0E0
   txtRenterName.DisableForeColor = &H0&
   
   txtDebitAmt.Enabled = False
   txtDebitAmt.TabStop = False
   txtDebitAmt.alignment = vbRightJustify
   txtDebitAmt.InputStyle = eNormal
   txtDebitAmt.DisableBackColor = &HE0E0E0
   txtDebitAmt.DisableForeColor = &H0&
   
   txtCreditAmt.Enabled = False
   txtCreditAmt.TabStop = False
   txtCreditAmt.alignment = vbRightJustify
   txtCreditAmt.InputStyle = eNormal
   txtCreditAmt.DisableBackColor = &HE0E0E0
   txtCreditAmt.DisableForeColor = &H0&
   
   txtBalanceAmt.Enabled = False
   txtBalanceAmt.TabStop = False
   txtBalanceAmt.alignment = vbRightJustify
   txtBalanceAmt.InputStyle = eNormal
   txtBalanceAmt.DisableBackColor = &HE0E0E0
   txtBalanceAmt.DisableForeColor = &H0&
   
   txtPeriod.Enabled = False
   txtPeriod.TabStop = False
   txtPeriod.alignment = vbCenter
   txtPeriod.InputStyle = eNumberOnly
   txtPeriod.DisableBackColor = &HE0E0E0
   txtPeriod.DisableForeColor = &H0&
   
   mskDate.Mask = "##/##/####"
   mskDate.TabStop = True
   
   cmdDate.TabStop = True
   
   txtDocNo.Enabled = True
   txtDocNo.TabStop = True
   txtDocNo.alignment = vbLeftJustify
   txtDocNo.InputStyle = eNormal
   txtDocNo.MaxLength = 20
   txtDocNo.MaxValue = 0
   txtDocNo.DisableBackColor = &HFFFFFF
   txtDocNo.DisableForeColor = &H0&
   
   txtDebit.Enabled = True
   txtDebit.TabStop = True
   txtDebit.alignment = vbLeftJustify
   txtDebit.InputStyle = eCurrency
   txtDebit.MaxLength = 0
   txtDebit.MaxValue = 100000000000000#
   txtDebit.DisableBackColor = &HFFFFFF
   txtDebit.DisableForeColor = &H0&
   
   cboOfficer.TabStop = True
   
   txtPosition.Enabled = True
   txtPosition.TabStop = True
   txtPosition.alignment = vbLeftJustify
   txtPosition.InputStyle = eNormal
   txtPosition.MaxLength = 100
   txtPosition.MaxValue = 0
   txtPosition.DisableBackColor = &HFFFFFF
   txtPosition.DisableForeColor = &H0&
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Function validateData_Header() As Boolean
On Error GoTo ErrHandle

   validateData_Header = False
   
   Dim clsR As clsRenter
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
         
   If Not AccValidate_Renter_Ex(cboRenter, txtRenter, txtRenterName, "ผู้เช่า", clsR, , True) Then
      mLock.UnlockUI
      If txtRenter.Visible And txtRenter.Enabled Then
         txtRenter.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not grdData.RowCount > 0 Then
      MsgBox GetMsg(Require_Data_InGrid, "วงเงินงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdAddList.Visible And cmdAddList.Enabled Then
         cmdAddList.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   validateData_Header = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateData_Header")
   err.Raise gErrhandler.LastErrNo, "validateData_Header", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim clsV As clsValidateCboOfficer
   Set clsV = New clsValidateCboOfficer
   
      
      If Not AccValidate_Date(mskDate.Text, "ลงวันที่", True, True) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtDocNo.Text) = "" Then
         MsgBox GetMsg(Missing_Data, "เอกสารอ้างอิงเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtDebit.Text) = "" Then
         MsgBox GetMsg(Missing_Data, "วงเงินงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtDebit.Visible And txtDebit.Enabled Then
            txtDebit.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
   If StrToDbl(txtDebit.Text) <= 0 Then
         Call MsgBox("วงเงินงบประมาณ ต้องมีค่ามากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDebit.Visible And txtDebit.Enabled Then
            txtDebit.SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
      If Trim$(cboOfficer.Text) = "" Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้บันทึก"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboOfficer.Visible And cboOfficer.Enabled Then
            cboOfficer.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtPosition.Text) = "" Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้บันทึก"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtPosition.Visible And txtPosition.Enabled Then
            txtPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      Call clsV.AddCombo(cboOfficer)
      If Not clsV.Validate Then
         GoTo BEFORE_EXIT
      End If
      
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   txtYear.TabIndex = Index
   Index = Index + 1
   txtRenter.TabIndex = Index
   Index = Index + 1
   cmdRenter.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   mskDate.TabIndex = Index
   Index = Index + 1
   cmdDate.TabIndex = Index
   Index = Index + 1
   txtDocNo.TabIndex = Index
   Index = Index + 1
   txtDebit.TabIndex = Index
   Index = Index + 1
   cboOfficer.TabIndex = Index
   Index = Index + 1
   txtPosition.TabIndex = Index
   Index = Index + 1
   cmdAddList.TabIndex = Index
   Index = Index + 1
   cmdEditList.TabIndex = Index
   Index = Index + 1
   cmdDeleteList.TabIndex = Index
   Index = Index + 1
   cmdSaveList.TabIndex = Index
   Index = Index + 1
   cmdCancelList.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = mode
   Call SetMode(Me, iMode)
   
   Select Case mode
      Case Initial, Ready
         txtYear.Locked = True
         txtYear.TabStop = False
         txtRenter.Locked = True
         txtRenter.TabStop = False
         cmdRenter.Enabled = False
         mskDate.Enabled = False
         cmdDate.Enabled = False
         txtDocNo.Locked = True
         txtDocNo.TabStop = False
         txtDebit.Locked = True
         txtDocNo.TabStop = False
         cboOfficer.Enabled = False
         txtPosition.Locked = True
         txtPosition.TabStop = False
         
         Call SetButtonDetail(Initial)
         
      Case Add, edit
         If iMode = Add Then
            txtYear.Locked = False
            txtYear.TabStop = True
            txtRenter.Locked = False
            txtRenter.TabStop = True
            cmdRenter.Enabled = True
         Else
            txtYear.Locked = True
            txtYear.TabStop = False
            txtRenter.Locked = True
            txtRenter.TabStop = False
            cmdRenter.Enabled = False
         End If
         
         Call SetButtonDetail(Ready)
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonDetail(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case Initial
         cmdAddList.Visible = False
         cmdAddList.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         cmdSaveList.Visible = False
         cmdSaveList.Enabled = False
         cmdCancelList.Visible = False
         cmdCancelList.Enabled = False

      Case Ready
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
         If grdData.RowCount > 0 Then
            cmdEditList.Visible = True
            cmdEditList.Enabled = True
            cmdDeleteList.Visible = True
            cmdDeleteList.Enabled = True
         
            mskDate.Enabled = True
            cmdDate.Enabled = True
            txtDocNo.Locked = False
            txtDocNo.TabStop = True
            txtDebit.Locked = False
            txtDocNo.TabStop = True
            cboOfficer.Enabled = True
            txtPosition.Locked = False
            txtPosition.TabStop = True
         Else
            cmdEditList.Visible = False
            cmdEditList.Enabled = False
            cmdDeleteList.Visible = False
            cmdDeleteList.Enabled = False
            
            mskDate.Enabled = False
            cmdDate.Enabled = False
            txtDocNo.Locked = True
            txtDocNo.TabStop = False
            txtDebit.Locked = True
            txtDebit.TabStop = False
            cboOfficer.Enabled = False
            txtPosition.Locked = True
            txtPosition.TabStop = False
         End If
         cmdSaveList.Visible = False
         cmdSaveList.Enabled = False
         cmdCancelList.Visible = False
         cmdCancelList.Enabled = False
         grdData.Enabled = True
         
      Case Add
         cmdAddList.Visible = True
         cmdAddList.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         cmdSaveList.Visible = True
         cmdSaveList.Enabled = True
         cmdCancelList.Visible = True
         cmdCancelList.Enabled = True
         grdData.Enabled = False
   
         mskDate.Enabled = True
         cmdDate.Enabled = True
         txtDocNo.Locked = False
         txtDocNo.TabStop = True
         txtDebit.Locked = False
         txtDocNo.TabStop = True
         cboOfficer.Enabled = True
         txtPosition.Locked = False
         txtPosition.TabStop = True
   
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"

   Call InitForm_Style(Me, True, True, True)
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   cboOfficer.Clone = gCboOfficer
   cboOfficer.LockLevel = cbsOffice
   
   cboRenter.Clear
   cboRenter.AddItem "กรมทางหลวง"
   cboRenter.AddItem "หน่วยงานราชการอื่น"
   cboRenter.AddItem "เอกชนนิติบุคคล"
   cboRenter.AddItem "บุคคลธรรมดา"
   
   cboRenter.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินงบประมาณ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินงบประมาณที่ใช้ไป", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 4, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 4, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 4, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 4, jgexAlignLeft, , , False)

   m_TotalWidth = 23
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtYear.Text = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   txtRenter.Text = mCArray(grdData.row, COL.C_RENTER_CODE)
   txtRenter.tag = mCArray(grdData.row, COL.C_RENTER_ID)
   txtRenterName.Text = mCArray(grdData.row, COL.C_RENTER_FIRST_NAME)
   txtPeriod.Text = mCArray(grdData.row, COL.C_DR_PERIOD)
   mskDate.Text = mCArray(grdData.row, COL.C_DR_REF_DOC_DATE)
   txtDocNo.Text = mCArray(grdData.row, COL.C_DR_REF_DOC_NO)
   txtDebit.Text = mCArray(grdData.row, COL.C_DR_FNC_AMT)
   cboOfficer.Text = mCArray(grdData.row, COL.C_DR_D_REC_NAME)
   txtPosition.Text = mCArray(grdData.row, COL.C_DR_D_REC_POS)
   txtCreateUser.Text = mCArray(grdData.row, COL.C_CREATE_USER)
   txtCreateDate.Text = mCArray(grdData.row, COL.C_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(grdData.row, COL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray(grdData.row, COL.C_UPDATE_DATETIME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub clearHeader()
On Error GoTo ErrHandle

   txtYear.Text = ""
   txtRenter.Text = ""
   txtDebitAmt.Text = ""
   txtCreditAmt.Text = ""
   txtBalanceAmt.Text = ""
   m_DR_FNC_AMT_ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearHeader")
   err.Raise gErrhandler.LastErrNo, "clearHeader", gErrhandler.LastErrMsg
End Sub

Private Sub clearDetail()
On Error GoTo ErrHandle

   txtPeriod.Text = ""
   mskDate.Text = gConstMskDate
   txtDocNo.Text = ""
   txtDebit.Text = ""
   cboOfficer.Text = ""
   txtPosition.Text = ""
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearDetail")
   err.Raise gErrhandler.LastErrNo, "clearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearGrid")
   err.Raise gErrhandler.LastErrNo, "clearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateAmt()
On Error GoTo ErrHandle

   Dim i As Long
   Dim dbl_DebitAmt As Double
   Dim dbl_CreditAmt As Double
   Dim dbl_BalanceAmt As Double
   
   dbl_DebitAmt = 0
   dbl_CreditAmt = 0
   dbl_BalanceAmt = 0
   
   For i = 1 To mCArray.ItemCount
      dbl_DebitAmt = dbl_DebitAmt + CDbl(Unformat_Money(mCArray(i, COL.C_DR_FNC_AMT)))
      dbl_CreditAmt = dbl_CreditAmt + CDbl(Unformat_Money(mCArray(i, COL.C_CR_AMT)))
      dbl_BalanceAmt = dbl_BalanceAmt + CDbl(Unformat_Money(mCArray(i, COL.C_BALANCE_AMT)))
   Next i
   
   txtDebitAmt.Text = Format_Money(str(dbl_DebitAmt))
   txtCreditAmt.Text = Format_Money(str(dbl_CreditAmt))
   txtBalanceAmt.Text = Format_Money(str(dbl_BalanceAmt))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateAmt")
   err.Raise gErrhandler.LastErrNo, "CalculateAmt", gErrhandler.LastErrMsg
End Sub

Private Function addDetail() As Boolean
On Error GoTo ErrHandle

   Dim str As String
   Dim pData(COL.C_COUNT) As String
   
   addDetail = False
   
   If Not AccValidate_Date_Compare(mskDate.Text, mCArray(grdData.RowCount, COL.C_DR_REF_DOC_DATE), "ลงวันที่งวดที่ " & txtPeriod.Text & " ", "ลงวันที่งวดที่ " & mCArray.ItemCount & " ", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   str = Trim$(txtPeriod.Text)
   
   pData(COL.C_BUDGET_YEAR) = txtYear.Text
   pData(COL.C_RENTER_CODE) = txtRenter.Text
   pData(COL.C_RENTER_ID) = txtRenter.tag
   pData(COL.C_RENTER_FIRST_NAME) = txtRenterName.Text
   pData(COL.C_DR_PERIOD) = Trim$(txtPeriod.Text)
   pData(COL.C_DR_REF_DOC_DATE) = Trim$(mskDate.Text)
   pData(COL.C_DR_REF_DOC_NO) = Trim$(txtDocNo.Text)
   pData(COL.C_DR_FNC_AMT) = Trim$(txtDebit.Text)
   pData(COL.C_CR_AMT) = "-"
   pData(COL.C_BALANCE_AMT) = Trim$(txtDebit.Text)
   pData(COL.C_DR_D_REC_NAME) = Trim$(cboOfficer.Text)
   pData(COL.C_DR_D_REC_POS) = Trim$(txtPosition.Text)
   
   mCArray.Add pData
   mCGridEX.Rebind
   grdData.row = mCArray.FindPattern(COL.C_DR_PERIOD, str)
   
   Call clearDetail
   
   addDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "addDetail")
   err.Raise gErrhandler.LastErrNo, "addDetail", gErrhandler.LastErrMsg
End Function

Private Function editDetail() As Boolean
On Error GoTo ErrHandle

   Dim pData(COL.C_COUNT) As String

   editDetail = False
   
   If grdData.row > 1 Then
      If Not AccValidate_Date_Compare(mskDate.Text, mCArray(grdData.row - 1, COL.C_DR_REF_DOC_DATE), "ลงวันที่งวดที่ " & txtPeriod.Text & " ", "ลงวันที่งวดที่ " & mCArray(grdData.row - 1, COL.C_DR_PERIOD) & " ", DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If grdData.row < mCArray.ItemCount Then
      If Not AccValidate_Date_Compare(mskDate.Text, mCArray(grdData.row + 1, COL.C_DR_REF_DOC_DATE), "ลงวันที่งวดที่ " & txtPeriod.Text & " ", "ลงวันที่งวดที่ " & mCArray(grdData.row + 1, COL.C_DR_PERIOD) & " ", DATECMP_GREATER) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   mCArray(grdData.row, COL.C_DR_PERIOD) = Trim$(txtPeriod.Text)
   mCArray(grdData.row, COL.C_DR_REF_DOC_DATE) = Trim$(mskDate.Text)
   mCArray(grdData.row, COL.C_DR_REF_DOC_NO) = Trim$(txtDocNo.Text)
   mCArray(grdData.row, COL.C_DR_FNC_AMT) = Trim$(txtDebit.Text)
   mCArray(grdData.row, COL.C_BALANCE_AMT) = Format_Number(str(CDbl(Unformat_Money(Trim$(txtDebit.Text))) - CDbl(Unformat_Money(mCArray(grdData.row, COL.C_CR_AMT)))))
   mCArray(grdData.row, COL.C_DR_D_REC_NAME) = Trim$(cboOfficer.Text)
   mCArray(grdData.row, COL.C_DR_D_REC_POS) = Trim$(txtPosition.Text)
      
   Call grdData.RefreshRowIndex(grdData.row)

   editDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "editDetail")
   err.Raise gErrhandler.LastErrNo, "editDetail", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
      
   GetData = False
   
   mCArray.Clear
        
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DR_FNC_AMT_ID", m_DR_FNC_AMT_ID) Then GoTo BEFORE_EXIT
                  
   If Not modUtil.CallService(gSaSc, "A2_GetDRFinancialAmt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, "REC_COUNT"))
   
   txtDebitAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "SUM_DR_FNC_AMT"))
   txtCreditAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "SUM_CR_AMT"))
   txtBalanceAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "SUM_BALANCE_AMT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode)
   
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")
         
      pData(COL.C_DR_FNC_AMT_ID) = cls.GetValue(i)
      pData(COL.C_DR_FNC_AMT_D_ID) = cls.GetValue(i)
      pData(COL.C_DR_PERIOD) = cls.GetValue(i)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(i)
      pData(COL.C_DR_REF_DOC_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.C_DR_REF_DOC_NO) = cls.GetValue(i)
      pData(COL.C_DR_FNC_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_DR_D_REC_NAME) = cls.GetValue(i)
      pData(COL.C_DR_D_REC_POS) = cls.GetValue(i)
      pData(COL.C_RENTER_ID) = cls.GetValue(i)
      pData(COL.C_RENTER_CODE) = cls.GetValue(i)
      pData(COL.C_RENTER_TITLE_NAME) = cls.GetValue(i)
      pData(COL.C_RENTER_FIRST_NAME) = cls.GetValue(i)
      pData(COL.C_RENTER_LAST_NAME) = cls.GetValue(i)
      pData(COL.C_CREATE_USER) = cls.GetValue(i)
      pData(COL.C_UPDATE_USER) = cls.GetValue(i)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(i))
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(i))
      pData(COL.C_INV_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_DCC_AMT) = Format_Money(cls.GetValue(i))
      
      pData(COL.C_CR_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "CR_AMT[" & i & "]"))
      pData(COL.C_BALANCE_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "BALANCE_AMT[" & i & "]"))
           
      mCArray.Add pData
   Next i

   GetData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sSERVICE_OPTION As String
   Dim sRENTER_ID As String
   Dim sBUDGET_YEAR As String
   Dim sDR_FNC_AMT_ID As String
   Dim sORG_ID As String
   Dim sREC_COUNT As String
   
   Dim i As Long
      
   InsertData = False
   
   If iMode = Add Then
      sSERVICE_OPTION = INSERT_OPTION
   ElseIf iMode = edit Then
      sSERVICE_OPTION = UPDATE_OPTION
   End If
   
   sRENTER_ID = txtRenter.tag
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sDR_FNC_AMT_ID = m_DR_FNC_AMT_ID
   sORG_ID = gUser.org_id
   sREC_COUNT = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DR_FNC_AMT_ID", sDR_FNC_AMT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", sREC_COUNT) Then GoTo BEFORE_EXIT
   
   For i = 0 To sREC_COUNT - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_PERIOD", mCArray(i + 1, COL.C_DR_PERIOD), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_REF_DOC_NO", mCArray(i + 1, COL.C_DR_REF_DOC_NO), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_REF_DOC_DATE", DateDMY2YMD(mCArray(i + 1, COL.C_DR_REF_DOC_DATE)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_FNC_AMT", Unformat_Money(mCArray(i + 1, COL.C_DR_FNC_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_D_REC_NAME", mCArray(i + 1, COL.C_DR_D_REC_NAME), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_D_REC_POS", mCArray(i + 1, COL.C_DR_D_REC_POS), i) Then GoTo BEFORE_EXIT
   Next i
                     
   If Not modUtil.CallService(gSaSc, "A2_InsDRFinancialAmt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   m_DR_FNC_AMT_ID = SASDGetValue(gSaSc, rcode, "DR_FNC_AMT_ID")
      
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sDR_FNC_AMT_ID As String
   Dim sORG_ID As String
   
   DeleteData = False
   
   sDR_FNC_AMT_ID = m_DR_FNC_AMT_ID
   sORG_ID = gUser.org_id
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DR_FNC_AMT_ID", sDR_FNC_AMT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A2_DelDRFinancialAmt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub cboOfficer_Change()
On Error GoTo ErrHandle

   txtPosition.Text = cboOfficer.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficer_Click()
On Error GoTo ErrHandle

   txtPosition.Text = cboOfficer.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call clearHeader
   Call clearDetail
   Call ClearGrid
   Call SetLocalMode(Add)
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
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

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   Call clearDetail
   Call SetButtonDetail(Add)
   txtPeriod.Text = mCArray.ItemCount + 1
   
   If mskDate.Visible And mskDate.Enabled Then
      mskDate.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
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

   If iMode = Add Then
      Call clearHeader
      Call clearDetail
      Call ClearGrid
      Call SetLocalMode(Initial)
   ElseIf iMode = edit Then
      Call GetData
      Call SetLocalMode(Ready)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If cmdSearch.Visible And cmdSearch.Enabled Then
      cmdSearch.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelList_Click()
On Error GoTo ErrHandle

   Call SetButtonDetail(Ready)
   
   If grdData.row > 0 Then
      Call SetFocusGrid
   Else
      Call clearDetail
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   Else
      Call clearHeader
      Call clearDetail
      Call ClearGrid
      Call SetLocalMode(Initial)
      mLock.UnlockUI
      If cmdSearch.Visible And cmdSearch.Enabled Then
         cmdSearch.SetFocus
      End If
   End If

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

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle
   
   Dim sDetail As String
   Dim i As Long
   
   sDetail = "วงเงินงบประมาณงวดที่ " & txtPeriod.Text & " "

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Call mCArray.Remove(grdData.row)
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, COL.C_DR_PERIOD) = i
   Next i
   mCGridEX.Rebind
   
   If Not grdData.RowCount > 0 Then
      Call clearDetail
   End If
   
   Call SetButtonDetail(Ready)
   Call CalculateAmt

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Call SetLocalMode(edit)
   
   If grdData.RowCount > 0 Then
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   Else
      If cmdAddList.Visible And cmdAddList.Enabled Then
         cmdAddList.SetFocus
      End If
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

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not editDetail Then
      GoTo BEFORE_EXIT
   End If

   Call CalculateAmt

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCL003
   Set frm = New frmACCL003
   
   frm.LOCK_CBO = False
   frm.RENTER_TYPE = RENTER_TYPE_CODE_A
   
   Load frm
   frm.Show vbModal
   
   If Not frm.Cancel Then
      txtRenter.Text = frm.renter_code
      txtRenter.tag = frm.renter_id
      txtRenterName.Text = frm.RENTER_NAME
   End If
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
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
   
   If Not validateData_Header Then
      GoTo BEFORE_EXIT
   End If

   If Not InsertData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetData Then
      GoTo BEFORE_EXIT
   Else
      Call SetLocalMode(Ready)
   End If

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

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not addDetail Then
      GoTo BEFORE_EXIT
   End If
   Call clearDetail
   txtPeriod.Text = mCArray.ItemCount + 1
   
   Call CalculateAmt
   
   If mskDate.Visible And mskDate.Enabled Then
      mskDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData
   
   If bFromS251 Then
      Call SetLocalMode(Add)
      txtYear.Text = mBudgetYear
   Else
      Call SetLocalMode(Initial)
   End If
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

'==================================== Button ====================================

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS204s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS204s
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      m_DR_FNC_AMT_ID = frm.P_DR_FNC_AMT_ID
      If Not GetData Then
         Call SetLocalMode(Initial)
         mLock.UnlockUI
         If cmdSearch.Visible And cmdSearch.Enabled Then
            cmdSearch.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         Call SetLocalMode(Ready)
         mLock.UnlockUI
         If grdData.Visible And grdData.Enabled Then
            grdData.SetFocus
         End If
      End If
   Else
      mLock.UnlockUI
      If cmdSearch.Visible And cmdSearch.Enabled Then
         cmdSearch.SetFocus
      End If
   End If

   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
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

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call SetFocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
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

Private Sub txtDebit_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDebit)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDebit_GotFocus")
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

Private Sub txtPosition_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPosition)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenter_Change()
On Error GoTo ErrHandle
   
   txtRenter.tag = ""
   txtRenterName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenter_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenter)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenter_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenter_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsRenter
   
   If Not AccGetRenter(cboRenter, txtRenter, txtRenterName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenter.tag = cls.gRenterID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenter_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
