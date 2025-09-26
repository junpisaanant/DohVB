VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS503 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12105
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   12105
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6700
      Left            =   0
      TabIndex        =   25
      Top             =   -60
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   43
         Top             =   6140
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   51
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   50
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   49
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
            TabIndex        =   48
            Top             =   120
            Width           =   675
         End
      End
      Begin EMS.SmartTextBox txtAccountType_Code 
         Height          =   315
         Left            =   1260
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   300
         Width           =   5655
         _ExtentX        =   9975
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้อมูลบัญชีลูก"
         Height          =   5350
         Left            =   5880
         TabIndex        =   27
         Top             =   750
         Width           =   5730
         Begin VB.ComboBox cboChildLocation 
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   3600
            Width           =   2925
         End
         Begin VB.CommandButton cmdChildCancel 
            Caption         =   "ยกเลิก"
            Height          =   375
            Left            =   4260
            TabIndex        =   23
            Top             =   4800
            Width           =   1335
         End
         Begin VB.CheckBox ChkChildAccountStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   1390
            TabIndex        =   18
            Top             =   4320
            Value           =   1  'Checked
            Width           =   855
         End
         Begin VB.CommandButton cmdChildAccount 
            Caption         =   "..."
            Height          =   320
            Left            =   2380
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   3960
            Width           =   375
         End
         Begin EMS.SmartTextBox txtChildAccName 
            Height          =   315
            Left            =   1390
            TabIndex        =   14
            Top             =   3240
            Width           =   4240
            _ExtentX        =   7488
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtChildAccCode 
            Height          =   315
            Left            =   1390
            TabIndex        =   13
            Top             =   2880
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdChildEdit 
            Caption         =   "แก้ไข"
            Height          =   375
            Left            =   1500
            TabIndex        =   20
            Top             =   4800
            Width           =   1335
         End
         Begin VB.CommandButton cmdChildAdd 
            Caption         =   "เพิ่ม"
            Height          =   375
            Left            =   120
            TabIndex        =   19
            Top             =   4800
            Width           =   1335
         End
         Begin GridEX20.GridEX grdChildAccount 
            Height          =   1920
            Left            =   120
            TabIndex        =   28
            Top             =   720
            Width           =   5460
            _ExtentX        =   9631
            _ExtentY        =   3387
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            TabKeyBehavior  =   1
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            SelectionStyle  =   1
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ItemCount       =   1
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS503.frx":0000
            FormatStyle(2)  =   "frmACCS503.frx":015C
            FormatStyle(3)  =   "frmACCS503.frx":020C
            FormatStyle(4)  =   "frmACCS503.frx":02C0
            FormatStyle(5)  =   "frmACCS503.frx":0398
            FormatStyle(6)  =   "frmACCS503.frx":0450
            FormatStyle(7)  =   "frmACCS503.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS503.frx":0550
         End
         Begin EMS.SmartTextBox txtChildGFMISName 
            Height          =   315
            Left            =   2780
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   3960
            Width           =   2865
            _ExtentX        =   5054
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
         Begin EMS.SmartTextBox txtChildGFMISCode 
            Height          =   315
            Left            =   1390
            TabIndex        =   16
            Top             =   3960
            Width           =   970
            _ExtentX        =   1720
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.CommandButton cmdChildSave 
            Caption         =   "บันทึก"
            Height          =   375
            Left            =   2880
            TabIndex        =   22
            Top             =   4800
            Width           =   1335
         End
         Begin VB.CommandButton cmdChildDelete 
            Caption         =   "ลบ"
            Height          =   375
            Left            =   2880
            TabIndex        =   21
            Top             =   4800
            Width           =   1335
         End
         Begin VB.Label lblChildAccount_Code 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชีลูก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   475
            TabIndex        =   41
            Top             =   2940
            Width           =   825
         End
         Begin VB.Label lblChildAccount_Name 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรหัสบัญชีลูก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   285
            TabIndex        =   40
            Top             =   3300
            Width           =   1020
         End
         Begin VB.Label lblChildAccount_Location 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งานที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   730
            TabIndex        =   39
            Top             =   3630
            Width           =   570
         End
         Begin VB.Label lblChildAccount_GFMIS 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "คู่กับบัญชี GFMIS"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   100
            TabIndex        =   38
            Top             =   4020
            Width           =   1200
         End
         Begin VB.Label lblChildAccount_Status 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   835
            TabIndex        =   37
            Top             =   4350
            Width           =   465
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้อมูลบัญชีย่อย"
         Height          =   5350
         Left            =   120
         TabIndex        =   26
         Top             =   750
         Width           =   5730
         Begin VB.ComboBox cboLocation 
            Height          =   315
            Left            =   1365
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   3600
            Width           =   2925
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิก"
            Height          =   375
            Left            =   4260
            TabIndex        =   12
            Top             =   4800
            Width           =   1335
         End
         Begin VB.ComboBox cboSort 
            Height          =   315
            Left            =   1370
            Style           =   2  'Dropdown List
            TabIndex        =   0
            Top             =   255
            Width           =   2300
         End
         Begin VB.CheckBox ChkItemAccountStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   1350
            TabIndex        =   7
            Top             =   4320
            Value           =   1  'Checked
            Width           =   855
         End
         Begin VB.CommandButton cmdItemAccount 
            Caption         =   "..."
            Height          =   320
            Left            =   2370
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   3960
            Width           =   375
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไข"
            Height          =   375
            Left            =   1500
            TabIndex        =   9
            Top             =   4800
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่ม"
            Height          =   375
            Left            =   120
            TabIndex        =   8
            Top             =   4800
            Width           =   1335
         End
         Begin GridEX20.GridEX grdItemAccount 
            Height          =   1905
            Left            =   120
            TabIndex        =   1
            Top             =   720
            Width           =   5460
            _ExtentX        =   9631
            _ExtentY        =   3360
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
            FormatStyle(1)  =   "frmACCS503.frx":0728
            FormatStyle(2)  =   "frmACCS503.frx":0884
            FormatStyle(3)  =   "frmACCS503.frx":0934
            FormatStyle(4)  =   "frmACCS503.frx":09E8
            FormatStyle(5)  =   "frmACCS503.frx":0AC0
            FormatStyle(6)  =   "frmACCS503.frx":0B78
            FormatStyle(7)  =   "frmACCS503.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmACCS503.frx":0C78
         End
         Begin EMS.SmartTextBox txtGFMISName 
            Height          =   315
            Left            =   2740
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   3960
            Width           =   2900
            _ExtentX        =   5106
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
         Begin EMS.SmartTextBox txtGFMISCode 
            Height          =   315
            Left            =   1365
            TabIndex        =   5
            Top             =   3960
            Width           =   990
            _ExtentX        =   1746
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Left            =   1365
            TabIndex        =   3
            Top             =   3240
            Width           =   4265
            _ExtentX        =   7514
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Left            =   1365
            TabIndex        =   2
            Top             =   2880
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบ"
            Height          =   375
            Left            =   2880
            TabIndex        =   10
            Top             =   4800
            Width           =   1335
         End
         Begin VB.CommandButton cmdSave 
            Caption         =   "บันทึก"
            Height          =   375
            Left            =   2880
            TabIndex        =   11
            Top             =   4800
            Width           =   1335
         End
         Begin VB.Label lblSort 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เรียงข้อมูลตาม"
            Height          =   210
            Left            =   195
            TabIndex        =   52
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label lblItemAccount_Code 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชีย่อย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   360
            TabIndex        =   33
            Top             =   2940
            Width           =   930
         End
         Begin VB.Label lblItemAccount_Name 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรหัสบัญชีย่อย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   165
            TabIndex        =   32
            Top             =   3300
            Width           =   1125
         End
         Begin VB.Label lblItemAccount_Location 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งานที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   720
            TabIndex        =   31
            Top             =   3630
            Width           =   570
         End
         Begin VB.Label lblItemAccount_Status 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   825
            TabIndex        =   30
            Top             =   4350
            Width           =   465
         End
         Begin VB.Label lblItemAccount_GFMIS 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "คู่กับบัญชี GFMIS"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   29
            Top             =   4020
            Width           =   1200
         End
      End
      Begin VB.Label lblAccountType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทบัญชี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   35
         Top             =   360
         Width           =   900
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   24
      Top             =   6690
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS503"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS503"
Private Const SCREEN_ID As String = "ACCS503"
Private Const TITLE_NAME As String = "ข้อมูลรหัสบัญชีย่อยในแต่ละประเภทบัญชี"
Private iMode As Enum_ScrMode

Private mCGridEX_ItemAccount As CGridEX
Private mCGridEX_ChildAccount As CGridEX
Private ItemAccountArray As CgrdArray
Private ChildAccountArray As CgrdArray
Private mChildCollection As Collection
Private Ref_code As String
Private bFromLoad As Boolean
Private mBUDGET_YEAR As String
Private mACC_GENUS_ID As String

Private mACC_GENUS_CODE As String
Private mACC_GENUS_NAME As String

Private iMode_Acc As Enum_ScrMode
Private iMode_Child As Enum_ScrMode

Private Const LOCATION_C_DESC = "ส่วนกลาง"
Private Const LOCATION_L_DESC = "ส่วนภูมิภาค"
Private Const LOCATION_A_DESC = "ทุกหน่วยงาน"

Private Enum COL_SUB_ACCOUNT
   ACC_ID = 0
   acc_code
   acc_name
   USE_LOCATION_NAME
   ACC_FLAG
   GFMIS_ACC_ID
   GFMIS_ACC_CODE
   GFMIS_ACC_NAME
   USABILITY_STATUS
   STATUS_NAME
   Create_User
   CREATE_DATETIME
   Update_User
   UPDATE_DATETIME
   USE_LOCATION
   Status
   count
End Enum

Private Enum COL_CHILD_ACCOUNT
   ACC_ID = 0
   acc_code
   acc_name
   USE_LOCATION
   ACC_FLAG
   REF_ACC_ID
   GFMIS_ACC_ID
   GFMIS_ACC_CODE
   GFMIS_ACC_NAME
   USABILITY_STATUS
   STATUS_NAME
   Create_User
   CREATE_DATETIME
   Update_User
   UPDATE_DATETIME
   Status
   count
   
End Enum

Public Property Let ACC_GENUS_CODE(val As String)
   mACC_GENUS_CODE = val
End Property
Public Property Let ACC_GENUS_NAME(val As String)
   mACC_GENUS_NAME = val
End Property

Public Property Let BUDGET_YEAR(val As String)
   mBUDGET_YEAR = val
End Property
Public Property Let ACC_GENUS_ID(val As String)
   mACC_GENUS_ID = val
End Property

Private Sub ClearField_NonClear_Header()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If obj.name <> txtAccountType_Code.name And obj.name <> cboSort.name Then
         Call ClearControlData(obj)
       End If
   Next obj
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub EnabledAccFrame(val As Boolean)
On Error GoTo ErrHandle
   If val And ItemAccountArray.ItemCount <= 0 And iMode_Acc = edit Then val = False

   txtAccCode.Locked = Not val
   txtAccName.Locked = Not val
   cboLocation.Enabled = val
   
   txtGFMISCode.Locked = Not val
   cmdItemAccount.Enabled = val
   ChkItemAccountStatus.Enabled = val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledAccFrame")
   Err.Raise gErrhandler.LastErrNo, "EnabledAccFrame", gErrhandler.LastErrMsg
End Sub
Private Sub EnabledChildFrame(val As Boolean)
On Error GoTo ErrHandle
   
   txtChildAccCode.Locked = Not val
   txtChildAccName.Locked = Not val
   cboChildLocation.Enabled = val
   
   txtChildGFMISCode.Locked = Not val
   cmdChildAccount.Enabled = val
   ChkChildAccountStatus.Enabled = val
   grdChildAccount.Enabled = val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledChildFrame")
   Err.Raise gErrhandler.LastErrNo, "EnabledChildFrame", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim ItemAccount_ColCount As Long, ChildAccount_ColCount As Long
Dim ItemAccount_GXColumns() As GXColumn, ChildAccount_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mChildCollection = New Collection

Set mCGridEX_ItemAccount = New CGridEX
Set mCGridEX_ChildAccount = New CGridEX

Set ItemAccountArray = New CgrdArray
Set ChildAccountArray = New CgrdArray

   Call Grid_Init_Default(grdItemAccount, False, True, True)
   Call Grid_Init_Default(grdChildAccount, False, True, True)

   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "ACCID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "รหัสบัญชีย่อย", 8, jgexAlignCenter)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชีย่อย", 24, jgexAlignLeft)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "ใช้งานที่", 15, jgexAlignLeft)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "ACC_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "GFMIS_ACC_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "คู่กับรหัสบัญชี GFMIS", 10, jgexAlignCenter)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "GFMIS_ACC_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "USABILITY_STATUS", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ItemAccount_GXColumns, ItemAccount_ColCount, jgexText, jgexEditNone, "สถานะ", 5, jgexAlignCenter)

   
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "ACCID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "รหัสบัญชีลูก", 8, jgexAlignCenter)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชีลูก", 24, jgexAlignLeft)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "ใช้งานที่", 15, jgexAlignLeft)
   
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "REF_ACC_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "ACC_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "GFMIS_ACC_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "คู่กับรหัสบัญชี GFMIS", 10, jgexAlignCenter)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "GFMIS_ACC_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "USABILITY_STATUS", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(ChildAccount_GXColumns, ChildAccount_ColCount, jgexText, jgexEditNone, "สถานะ", 5, jgexAlignCenter)


   m_TotalWidth = 61
   Call CrateGrid(grdItemAccount, ItemAccount_GXColumns, m_TotalWidth)
   Call CrateGrid(grdChildAccount, ChildAccount_GXColumns, m_TotalWidth)

   grdItemAccount.Columns(COL_SUB_ACCOUNT.acc_code + 1).Width = 1635
   grdItemAccount.Columns(COL_SUB_ACCOUNT.acc_name + 1).Width = 3005
   grdItemAccount.Columns(COL_SUB_ACCOUNT.USE_LOCATION_NAME + 1).Width = 2005
   grdItemAccount.Columns(COL_SUB_ACCOUNT.GFMIS_ACC_CODE + 1).Width = 1995
   grdItemAccount.Columns(COL_SUB_ACCOUNT.STATUS_NAME + 1).Width = 1005
   
   grdChildAccount.Columns(COL_CHILD_ACCOUNT.acc_code + 1).Width = 1635
   grdChildAccount.Columns(COL_CHILD_ACCOUNT.acc_name + 1).Width = 3005
   grdChildAccount.Columns(COL_CHILD_ACCOUNT.USE_LOCATION + 1).Width = 2005
   grdChildAccount.Columns(COL_CHILD_ACCOUNT.GFMIS_ACC_CODE + 1).Width = 1995
   grdChildAccount.Columns(COL_CHILD_ACCOUNT.STATUS_NAME + 1).Width = 1005

   Call ItemAccountArray.init(COL_SUB_ACCOUNT.count)
   Call ChildAccountArray.init(COL_CHILD_ACCOUNT.count)


   Call mCGridEX_ItemAccount.InitObject(grdItemAccount, ItemAccountArray, , False)
   Call mCGridEX_ChildAccount.InitObject(grdChildAccount, ChildAccountArray, , False)

   mCGridEX_ItemAccount.AutoSortColumn = False
   mCGridEX_ItemAccount.NotColumnResize = True
   
   mCGridEX_ChildAccount.AutoSortColumn = False
   mCGridEX_ChildAccount.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadDataAccount() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim RowcountDetail As Long
Dim tmpMarray As CgrdArray
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim i As Long
Dim j As Long
Dim sort As String
Dim pData() As String
LoadDataAccount = False

  pSASD = gSaSc.SASDAlloc
   ItemAccountArray.Clear
   
   If cboSort.listindex = 0 Then
      sort = "I"
   Else
      sort = "N"
   End If
   
   
   Set mChildCollection = New Collection
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_ID", mACC_GENUS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", sort) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_LstAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, Rowcount, COL_SUB_ACCOUNT.count, rcode) Then GoTo BEFORE_EXIT
   

   
   For i = 0 To Rowcount - 1
      Call cls.SetValue(i, "RECORD")
      ReDim pData(COL_SUB_ACCOUNT.count) As String
      
      pData(COL_SUB_ACCOUNT.ACC_ID) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.acc_code) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.acc_name) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.USE_LOCATION) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.ACC_FLAG) = cls.GetValue(i)
      
      pData(COL_SUB_ACCOUNT.USE_LOCATION_NAME) = GetLocation_StatusName(pData(COL_SUB_ACCOUNT.USE_LOCATION))
   
      If pData(COL_SUB_ACCOUNT.USE_LOCATION) = "A" Then
         
      ElseIf pData(COL_SUB_ACCOUNT.USE_LOCATION) = "C" Then
         
      Else
         
      End If
   
      pData(COL_SUB_ACCOUNT.GFMIS_ACC_ID) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.GFMIS_ACC_CODE) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.GFMIS_ACC_NAME) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.USABILITY_STATUS) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.Status) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.Create_User) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.Update_User) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.CREATE_DATETIME) = cls.GetValue(i)
      pData(COL_SUB_ACCOUNT.UPDATE_DATETIME) = cls.GetValue(i)
      
      pData(COL_SUB_ACCOUNT.STATUS_NAME) = GetAcc_StatusName(pData(COL_SUB_ACCOUNT.Status))
      
      ItemAccountArray.Add pData
      
      
      RowcountDetail = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT[" & i & "]"))
      ReDim pData(COL_CHILD_ACCOUNT.count) As String
      
      Call cls2.init(gSaSc, RowPipe, RowcountDetail, COL_CHILD_ACCOUNT.count, rcode)
      
      Set tmpMarray = New CgrdArray
      Call tmpMarray.init(COL_CHILD_ACCOUNT.count)
      
      For j = 0 To RowcountDetail - 1
         Call cls2.SetValue(j, "RECORD[" & i & "]")
         
          
         pData(COL_CHILD_ACCOUNT.ACC_ID) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.acc_code) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.acc_name) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.USE_LOCATION) = GetLocation_StatusName(cls2.GetValue(j))
         pData(COL_CHILD_ACCOUNT.ACC_FLAG) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.REF_ACC_ID) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.GFMIS_ACC_ID) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.GFMIS_ACC_CODE) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.GFMIS_ACC_NAME) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.USABILITY_STATUS) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.Status) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.Create_User) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.Update_User) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.CREATE_DATETIME) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.UPDATE_DATETIME) = cls2.GetValue(j)
         pData(COL_CHILD_ACCOUNT.STATUS_NAME) = GetAcc_StatusName(pData(COL_CHILD_ACCOUNT.Status))
         
         tmpMarray.Add pData
      Next j
      
      mChildCollection.Add tmpMarray
      
   Next i
   
   mCGridEX_ItemAccount.Rebind
   
   Call FocusGrid
LoadDataAccount = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataAccount")
   Err.Raise gErrhandler.LastErrNo, "LoadDataAccount", gErrhandler.LastErrMsg
End Function
Private Function LoadDataGfmis(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
Dim Code As String
Dim name As String
Dim Id As String

   LoadDataGfmis = False
 
   Call LoadGfmis(Trim$(txt.Text), txtMsgDetail, Code, name, Id)
   
   
   txtName.Text = name
   txt.tag = Id
   txt.Text = Code
   
   LoadDataGfmis = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataGfmis")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function


Private Sub cboSort_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LoadDataAccount Then GoTo BEFORE_EXIT
   
   Call FocusGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSort_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LoadDataAccount Then GoTo BEFORE_EXIT
   
   Call FocusGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Call SetMode_Account(Add)
   Call SetMode_Child(Accept)
   ChkItemAccountStatus.value = vbChecked
   mLock.UnlockUI
   txtAccCode.SetFocus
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
   
   Call ClearField_NonClear_Header
   If ItemAccountArray.ItemCount > 0 Then
      Call SetMode_Account(Ready)
   Else
      Call SetMode_Account(Initial)
   End If
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChildAdd_Click()
On Error GoTo ErrHandle
   
   Call SetMode_Account(Accept)
   Call SetMode_Child(Add)
   mLock.UnlockUI
   txtChildAccCode.SetFocus
   ChkChildAccountStatus.value = vbChecked
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChildAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChildCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearChildField
   If iMode_Child = edit Then
      Call SetMode_Child(Ready)
   Else
      Call SetMode_Child(Initial)
   End If
   
   If ItemAccountArray.ItemCount > 0 Then
      Call SetMode_Account(Ready)
   Else
      Call SetMode_Account(Initial)
   End If
   
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChildCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChildDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim row As Long
   
   row = grdItemAccount.row
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "บัญชีลูก"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteDataChild Then GoTo BEFORE_EXIT
   
   Call LoadDataAccount
   
   If ChildAccountArray.ItemCount > 0 Then
      Call SetMode_Child(Ready)
   End If
   
   grdItemAccount.row = row
   Call FocusGrid
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChildDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChildEdit_Click()
On Error GoTo ErrHandle

   Call SetMode_Account(Accept)
   Call SetMode_Child(edit)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChildEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChildSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   Dim j As Long
   Dim strChk As String
   Dim modeAdd As Boolean
   i = grdItemAccount.row
   j = grdChildAccount.row
   strChk = txtChildAccCode.Text
   If Not ValidateData_Child Then GoTo BEFORE_EXIT

   If iMode_Child = Add Then
      modeAdd = True
      If Not InsertDataChild Then GoTo BEFORE_EXIT
   ElseIf iMode_Child = edit Then
      If Not UpdateDataChild Then GoTo BEFORE_EXIT
   End If
   iMode_Acc = Ready
   Call LoadDataAccount
   grdItemAccount.row = i
   Call FocusGrid
   If modeAdd Then
      Call SetMode_Account(Accept)
      Call SetMode_Child(Add)
   Else
      Call SetMode_Account(Ready)
   End If
   

   grdChildAccount.row = ChildAccountArray.FindPattern(COL_CHILD_ACCOUNT.acc_code, strChk)
   
   If iMode_Child = Add Then
      mLock.UnlockUI
      txtChildAccCode.SetFocus
      ChkChildAccountStatus.value = vbChecked
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChildSave_Click")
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
   Dim row As Long
   If MsgBox(GetMsg(Delete_Data_Confirm, "บัญชีย่อย"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   row = grdItemAccount.row
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call LoadDataAccount
   
   If ItemAccountArray.ItemCount > 0 Then
      Call SetMode_Account(Ready)
      
      If row > grdChildAccount.row Then row = row - 1
      grdChildAccount.row = row - 1
      
      Call FocusGrid
      
   Else
   
      ItemAccountArray.Clear
      ChildAccountArray.Clear
      Set mChildCollection = New Collection

      Call ClearField_NonClear_Header
      Call SetMode_Account(Initial)
      Call SetMode_Child(Initial)
      
      mCGridEX_ItemAccount.Rebind
      mCGridEX_ChildAccount.Rebind
      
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   
   Call SetMode_Account(edit)
   Call SetMode_Child(Accept)
   
   mLock.UnlockUI
   txtAccCode.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData_Child() As Boolean
On Error GoTo ErrHandle
   ValidateData_Child = False
   
   If Trim$(txtChildAccCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblChildAccount_Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtChildAccCode.Enabled Then txtChildAccCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtChildAccCode.Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblChildAccount_Code.Caption, "[ยาวไม่เกิน 20 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtChildAccCode.Enabled Then txtChildAccCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtChildAccName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblChildAccount_Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtChildAccName.Enabled Then txtChildAccName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtChildAccName.Text)) > 250 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblChildAccount_Name.Caption, "[ยาวไม่เกิน 250 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtChildAccName.Enabled Then txtChildAccName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboChildLocation.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblChildAccount_Location(1).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboChildLocation.Enabled Then cboChildLocation.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtChildGFMISCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblChildAccount_GFMIS.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtChildGFMISCode.Enabled Then txtChildGFMISCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtChildGFMISName.Text) = "" Then
      If Not LoadDataGfmis(txtChildGFMISCode, txtChildGFMISName, lblChildAccount_GFMIS.Caption) Then mLock.UnlockUI: txtGFMISCode.SetFocus: GoTo BEFORE_EXIT
   End If
   

   
   ValidateData_Child = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Child")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Child", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_Acc() As Boolean
On Error GoTo ErrHandle
   ValidateData_Acc = False
   
   If Trim$(txtAccCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblItemAccount_Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtAccCode.Enabled Then txtAccCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtAccCode.Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblItemAccount_Code.Caption, "[ยาวไม่เกิน 20 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtAccCode.Enabled Then txtAccCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtAccName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblItemAccount_Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtAccName.Enabled Then txtAccName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtAccName.Text)) > 250 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblItemAccount_Name.Caption, "[ยาวไม่เกิน 250 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtAccName.Enabled Then txtAccName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboLocation.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblItemAccount_Location(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboLocation.Enabled Then cboLocation.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtGFMISCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblItemAccount_GFMIS.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtGFMISCode.Enabled Then txtGFMISCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtGFMISName.Text) = "" Then
      If Not LoadDataGfmis(txtGFMISCode, txtGFMISName, lblItemAccount_GFMIS.Caption) Then mLock.UnlockUI: txtGFMISCode.SetFocus: GoTo BEFORE_EXIT
   End If
   
'   If iMode_Acc = Add Then
'         If Not ChkDupGridData(ItemAccountArray, txtAccCode.Text, 0, COL_SUB_ACCOUNT.acc_code, "รหัสบัญชีย่อย") Then
'         mLock.UnlockUI
'         If txtAccCode.Enabled Then txtAccCode.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'      If Not ChkDupGridData(ItemAccountArray, txtAccName.Text, 0, COL_SUB_ACCOUNT.acc_name, "ชื่อบัญชีย่อย") Then
'         mLock.UnlockUI
'         If txtAccName.Enabled Then txtAccName.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   Else
'      If Not ChkDupGridData(ItemAccountArray, txtAccCode.Text, grdItemAccount.row, COL_SUB_ACCOUNT.acc_code, "รหัสบัญชีย่อย") Then
'         mLock.UnlockUI
'         If txtAccCode.Enabled Then txtAccCode.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'
'      If Not ChkDupGridData(ItemAccountArray, txtAccName.Text, grdItemAccount.row, COL_SUB_ACCOUNT.acc_name, "ชื่อบัญชีย่อย") Then
'         mLock.UnlockUI
'         If txtAccName.Enabled Then txtAccName.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   ValidateData_Acc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Acc")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Acc", gErrhandler.LastErrMsg
End Function
Private Sub ChkErrAcc()
On Error GoTo ErrHandle
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkErrAcc")
   Err.Raise gErrhandler.LastErrNo, "ChkErrAcc", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim strChk As String
   
   strChk = txtAccCode.Text
   If Not ValidateData_Acc Then GoTo BEFORE_EXIT

   If iMode_Acc = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode_Acc = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   Call LoadDataAccount
   If iMode_Acc = Add Then
      Call SetMode_Account(Add)
   Else
      Call SetMode_Account(Ready)
   End If
   
   grdItemAccount.row = ItemAccountArray.FindPattern(COL_SUB_ACCOUNT.acc_code, strChk)
   
   
   Call FocusGrid
   
   If iMode_Acc = Add Then
      mLock.UnlockUI
      txtAccCode.SetFocus
      ChkItemAccountStatus.value = vbChecked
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



Private Function DeleteDataChild() As Boolean
On Error GoTo ErrHandle
DeleteDataChild = False
Dim pSASD As Long
Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVarChild(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_DelChildAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT



DeleteDataChild = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
DeleteData = False
Dim pSASD As Long
Dim rcode As Long
   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_DelSubAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
 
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

Private Function UpdateDataChild() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
UpdateDataChild = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVarChild(pSASD) Then GoTo BEFORE_EXIT
   
   
   If Not CallService(gSaSc, "A5_UpdAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

UpdateDataChild = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDataChild")
   Err.Raise gErrhandler.LastErrNo, "UpdateDataChild", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
UpdateData = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_UpdAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Function InsertDataChild() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

InsertDataChild = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVarChild(pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_InsAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT


InsertDataChild = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertDataChild")
   Err.Raise gErrhandler.LastErrNo, "InsertDataChild", gErrhandler.LastErrMsg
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

   If Not CallService(gSaSc, "A5_InsAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT


InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function AddVarChild(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim userLocation As String
   AddVarChild = False
   

   Select Case cboChildLocation.Text
      Case LOCATION_A_DESC: userLocation = "A"
      Case LOCATION_C_DESC: userLocation = "C"
      Case LOCATION_L_DESC: userLocation = "L"
   End Select


   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_ID", mACC_GENUS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE", Trim$(txtChildAccCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_NAME", Trim$(txtChildAccName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_LOCATION", userLocation) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_FLAG", "C") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_ACC_ID", ItemAccountArray(grdItemAccount.row, COL_SUB_ACCOUNT.ACC_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_ID", txtChildGFMISCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USABILITY_STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", IIf(val(ChkChildAccountStatus.value) <> 0, "Y", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", ChildAccountArray(grdChildAccount.row, COL_CHILD_ACCOUNT.ACC_ID)) Then GoTo BEFORE_EXIT
   AddVarChild = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function
Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim userLocation As String
   AddVar = False
   
   Select Case cboLocation.Text
      Case LOCATION_A_DESC: userLocation = "A"
      Case LOCATION_C_DESC: userLocation = "C"
      Case LOCATION_L_DESC: userLocation = "L"
   End Select

   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_ID", mACC_GENUS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE", Trim$(txtAccCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_NAME", Trim$(txtAccName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_LOCATION", userLocation) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_FLAG", "S") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_ACC_ID", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_ID", txtGFMISCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USABILITY_STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", IIf(val(ChkItemAccountStatus.value) <> 0, "Y", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", ItemAccountArray(grdItemAccount.row, COL_SUB_ACCOUNT.ACC_ID)) Then GoTo BEFORE_EXIT
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX_ItemAccount = New CGridEX
   Set ItemAccountArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD_SUB"
   cmdEdit.tag = "EDIT_SUB"
   cmdDelete.tag = "DELETE_SUB"
   cmdChildAdd.tag = "ADD_CHILD"
   cmdChildEdit.tag = "EDIT_CHILD"
   cmdChildDelete.tag = "DELETE_CHILD"
   

   cboSort.AddItem ("รหัสบัญชี")
   cboSort.AddItem ("ชื่อรหัสบัญชี")
   cboSort.listindex = 0
   
   cboLocation.AddItem (LOCATION_C_DESC)
   cboLocation.AddItem (LOCATION_L_DESC)
   cboLocation.AddItem (LOCATION_A_DESC)
   cboChildLocation.AddItem (LOCATION_C_DESC)
   cboChildLocation.AddItem (LOCATION_L_DESC)
   cboChildLocation.AddItem (LOCATION_A_DESC)
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   Call ClearField_NonClear_Header
   If Not LoadDataAccount Then
      Call SetMode_Account(Initial)
      Call SetMode_Child(Initial)
   Else
      Call SetMode_Account(Ready)
      Call SetMode_Child(Ready)
   End If
   Call FocusGrid
   txtAccountType_Code.Text = mACC_GENUS_CODE & " : " & mACC_GENUS_NAME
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

Private Sub cmdItemAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS521
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS521
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      txtGFMISCode.Text = frm.gGFMIS_ACC_CODE
      txtGFMISName.Text = frm.gGFMIS_ACC_NAME
      txtGFMISCode.tag = frm.gGFMIS_ACC_ID
   End If
   mLock.UnlockUI
   
   txtGFMISCode.SetFocus

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChildAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS521
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS521
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtChildGFMISCode.Text = frm.gGFMIS_ACC_CODE
      txtChildGFMISName.Text = frm.gGFMIS_ACC_NAME
      txtChildGFMISCode.tag = frm.gGFMIS_ACC_ID
   End If
   mLock.UnlockUI
   
   txtChildGFMISCode.SetFocus

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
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

Private Sub ClearChildField()
On Error GoTo ErrHandle
 
   txtChildAccCode.Text = ""
   txtChildAccName.Text = ""
   txtChildGFMISCode.Text = ""
   txtChildGFMISName.Text = ""
   cboChildLocation.listindex = -1
   
   ChkChildAccountStatus.value = vbUnchecked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearChildField")
   Err.Raise gErrhandler.LastErrNo, "ClearChildField", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGridDetail()
On Error GoTo ErrHandle
Dim row As Long
   row = grdChildAccount.row
   If iMode_Child <> Ready Then GoTo BEFORE_EXIT
   Call ClearChildField
   If row <= 0 Then
      cmdChildDelete.Enabled = False
      cmdChildEdit.Enabled = False
      GoTo BEFORE_EXIT
   Else
      cmdChildDelete.Enabled = cBoolTag(cmdChildDelete.tag)
      cmdChildEdit.Enabled = cBoolTag(cmdChildEdit.tag)
   End If
      
   txtChildAccCode.Text = ChildAccountArray(row, COL_CHILD_ACCOUNT.acc_code)
   txtChildAccName.Text = ChildAccountArray(row, COL_CHILD_ACCOUNT.acc_name)
   txtChildGFMISCode.Text = ChildAccountArray(row, COL_CHILD_ACCOUNT.GFMIS_ACC_CODE)
   txtChildGFMISName.Text = ChildAccountArray(row, COL_CHILD_ACCOUNT.GFMIS_ACC_NAME)
   txtChildGFMISCode.tag = ChildAccountArray(row, COL_CHILD_ACCOUNT.GFMIS_ACC_ID)

  
   cboChildLocation.Text = ChildAccountArray(row, COL_CHILD_ACCOUNT.USE_LOCATION)
     

   txtCreateUser.Text = ChildAccountArray(row, COL_CHILD_ACCOUNT.Create_User)
   txtUpdateUser.Text = ChildAccountArray(row, COL_CHILD_ACCOUNT.Update_User)
   txtCreateDate.Text = ThaiDate(ChildAccountArray(row, COL_CHILD_ACCOUNT.CREATE_DATETIME))
   txtUpdateDate.Text = ThaiDate(ChildAccountArray(row, COL_CHILD_ACCOUNT.UPDATE_DATETIME))
   
   If ChildAccountArray(row, COL_CHILD_ACCOUNT.Status) = "Y" Then
      ChkChildAccountStatus.value = vbChecked
   Else
      ChkChildAccountStatus.value = vbUnchecked
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGridDetail")
   Err.Raise gErrhandler.LastErrNo, "FocusGridDetail", gErrhandler.LastErrMsg
End Sub
Private Sub SetMode_Child(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode_Child = mode
   
   cmdChildEdit.Enabled = cBoolTag(cmdChildEdit.tag)
   cmdChildDelete.Enabled = cBoolTag(cmdChildDelete.tag)
   cmdChildAdd.Enabled = cBoolTag(cmdChildAdd.tag)

   
   Select Case mode
      Case Initial
         cmdChildEdit.Visible = False
         cmdChildDelete.Visible = False
         cmdChildSave.Visible = False
         cmdChildCancel.Visible = False
         cmdChildAdd.Visible = True
         Call EnabledChildFrame(False)
         Call EnabledAccFrame(False)
         
      Case Add, edit
         cmdChildAdd.Visible = False
         cmdChildEdit.Visible = False
         cmdChildDelete.Visible = False
         If mode = Add Then
            cmdChildAdd.Visible = True
            cmdChildAdd.Enabled = False
            Call ClearChildField
         Else
            cmdChildEdit.Visible = True
            cmdChildEdit.Enabled = False
         End If
         cmdChildSave.Enabled = True
         cmdChildCancel.Enabled = True
         cmdChildSave.Visible = True
         cmdChildCancel.Visible = True
         cmdChildDelete.Visible = False
         
         Call EnabledChildFrame(True)
         Call EnabledAccFrame(False)
         grdItemAccount.Enabled = False
         grdChildAccount.Enabled = False
         cboSort.Enabled = False
      Case Ready
         cmdChildDelete.Visible = True
         cmdChildSave.Enabled = False
         cmdChildCancel.Enabled = False
         cmdChildSave.Visible = False
         cmdChildCancel.Visible = False
         cmdChildEdit.Visible = True
         cmdChildDelete.Visible = True
         cmdChildAdd.Visible = True
         cmdChildDelete.Visible = True
         Call EnabledChildFrame(False)
         grdChildAccount.Enabled = True
         grdItemAccount.Enabled = True
         cboSort.Enabled = True
         grdChildAccount.Enabled = True
      Case Accept
         cmdChildAdd.Visible = False
         cmdChildEdit.Visible = False
         cmdChildDelete.Visible = False
         Call EnabledChildFrame(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode_Child")
   Err.Raise gErrhandler.LastErrNo, "SetMode_Child", gErrhandler.LastErrMsg
End Sub
Private Sub SetMode_Account(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   iMode_Acc = mode
   
   cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
   cmdAdd.Enabled = cBoolTag(cmdAdd.tag)

   
   Select Case mode
      Case Initial
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         Call EnabledAccFrame(False)
         cboSort.Enabled = True
      Case Add, edit
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         If mode = Add Then
            cmdAdd.Visible = True
            cmdAdd.Enabled = False
            Call ClearField_NonClear_Header
         Else
            cmdEdit.Visible = True
            cmdEdit.Enabled = False
         End If
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         cmdSave.Visible = True
         cmdCancel.Visible = True
         Call EnabledAccFrame(True)
         Call EnabledChildFrame(False)
         grdItemAccount.Enabled = False
         cboSort.Enabled = False
      Case Ready
         cmdDelete.Visible = True
         cmdSave.Enabled = False
         cmdCancel.Enabled = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdAdd.Visible = True
         Call EnabledAccFrame(False)
         grdItemAccount.Enabled = True
         cboSort.Enabled = True
      Case Accept
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         Call EnabledAccFrame(False)
         cboSort.Enabled = False
   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode_Account")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub FocusGrid()
On Error GoTo ErrHandle
Dim row As Long
   
   row = grdItemAccount.row
   If iMode_Acc <> Ready Then GoTo BEFORE_EXIT
   If row <= 0 Then
      cmdDelete.Enabled = False
      cmdEdit.Enabled = False
      GoTo BEFORE_EXIT
   Else
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
   End If
   
   
   txtAccCode.Text = ItemAccountArray(row, COL_SUB_ACCOUNT.acc_code)
   txtAccName.Text = ItemAccountArray(row, COL_SUB_ACCOUNT.acc_name)
   txtGFMISCode.Text = ItemAccountArray(row, COL_SUB_ACCOUNT.GFMIS_ACC_CODE)
   txtGFMISName.Text = ItemAccountArray(row, COL_SUB_ACCOUNT.GFMIS_ACC_NAME)
   txtGFMISCode.tag = ItemAccountArray(row, COL_SUB_ACCOUNT.GFMIS_ACC_ID)
   
   cboLocation.Text = GetLocation_StatusName(ItemAccountArray(row, COL_SUB_ACCOUNT.USE_LOCATION))
      
   If ItemAccountArray(row, COL_SUB_ACCOUNT.Status) = "Y" Then
      ChkItemAccountStatus.value = vbChecked
   Else
      ChkItemAccountStatus.value = vbUnchecked
   End If
   
   Call CloneMarray(mChildCollection.Item(row), ChildAccountArray)

   txtCreateUser.Text = ItemAccountArray(row, COL_SUB_ACCOUNT.Create_User)
   txtUpdateUser.Text = ItemAccountArray(row, COL_SUB_ACCOUNT.Update_User)
   txtCreateDate.Text = ThaiDate(ItemAccountArray(row, COL_SUB_ACCOUNT.CREATE_DATETIME))
   txtUpdateDate.Text = ThaiDate(ItemAccountArray(row, COL_SUB_ACCOUNT.UPDATE_DATETIME))
   
   mCGridEX_ChildAccount.Rebind
   If ChildAccountArray.ItemCount > 0 Then
      Call SetMode_Child(Ready)
      Call FocusGridDetail
   Else
      Call SetMode_Child(Initial)
   End If
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub CloneMarray(frArray As CgrdArray, toArray As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim pData() As String

   toArray.Clear
   For i = 1 To frArray.ItemCount
      ReDim pData(frArray.ColumnCount) As String
      For j = 0 To frArray.ColumnCount - 1
         pData(j) = frArray(i, j)
      Next j
      toArray.Add pData
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneMarray")
   Err.Raise gErrhandler.LastErrNo, "CloneMarray", gErrhandler.LastErrMsg
End Sub

Private Sub grdChildAccount_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   
   Call FocusGridDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdChildAccount_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdItemAccount_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdItemAccount_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChildGFMISCode_Change()
On Error GoTo ErrHandle

   txtChildGFMISName.Text = ""
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChildGFMISCode_Change")
   MsgBox gErrhandler.LastErrMsg

End Sub

Private Sub txtChildGFMISCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Not LoadDataGfmis(txtChildGFMISCode, txtChildGFMISName, lblChildAccount_GFMIS.Caption) Then mLock.UnlockUI: txtChildGFMISCode.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtChildGFMISCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtGFMISCode_Change()
On Error GoTo ErrHandle

   txtGFMISName.Text = ""
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtGFMISCode_Change")
   MsgBox gErrhandler.LastErrMsg

End Sub

Private Sub txtGFMISCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Not LoadDataGfmis(txtGFMISCode, txtGFMISName, lblItemAccount_GFMIS.Caption) Then mLock.UnlockUI: txtGFMISCode.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtGFMISCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub
Private Function GetAcc_StatusName(sData) As String
On Error GoTo ErrHandle
   
   Select Case sData
      Case "Y": GetAcc_StatusName = "ใช้งาน"
      Case "N": GetAcc_StatusName = "ยกเลิก"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAcc_StatusName")
   Err.Raise gErrhandler.LastErrNo, "GetAcc_StatusName", gErrhandler.LastErrMsg
End Function
Private Function GetLocation_StatusName(sData) As String
On Error GoTo ErrHandle
   Select Case sData
      Case "C": GetLocation_StatusName = LOCATION_C_DESC
      Case "L": GetLocation_StatusName = LOCATION_L_DESC
      Case "A": GetLocation_StatusName = LOCATION_A_DESC
   End Select
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLocation_StatusName")
   Err.Raise gErrhandler.LastErrNo, "GetLocation_StatusName", gErrhandler.LastErrMsg
End Function
