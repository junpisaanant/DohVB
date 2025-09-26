VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS504 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7530
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11925
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7530
   ScaleWidth      =   11925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   15
      Top             =   6700
      Width           =   1335
   End
   Begin EMS.SmartTextBox txtYear 
      Height          =   315
      Left            =   1650
      TabIndex        =   0
      Top             =   120
      Width           =   795
      _ExtentX        =   1402
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
      InputStyle      =   1
      MaxLength       =   4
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
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำข้อมูลประเภทรายรับ"
      Height          =   375
      Left            =   0
      TabIndex        =   12
      Top             =   6700
      Width           =   2205
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   2250
      TabIndex        =   13
      Top             =   6700
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   17
      Top             =   -90
      Width           =   11715
      Begin VB.ComboBox cboSort 
         Height          =   315
         Left            =   4920
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   180
         Width           =   2145
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2595
         Left            =   180
         TabIndex        =   2
         Top             =   585
         Width           =   11360
         _ExtentX        =   20029
         _ExtentY        =   4577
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
         FormatStyle(1)  =   "frmACCS504.frx":0000
         FormatStyle(2)  =   "frmACCS504.frx":00E0
         FormatStyle(3)  =   "frmACCS504.frx":023C
         FormatStyle(4)  =   "frmACCS504.frx":02EC
         FormatStyle(5)  =   "frmACCS504.frx":03A0
         FormatStyle(6)  =   "frmACCS504.frx":0478
         FormatStyle(7)  =   "frmACCS504.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS504.frx":0550
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   20
         Top             =   6140
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   21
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
            TabIndex        =   22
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
            TabIndex        =   23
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
            TabIndex        =   24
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
            TabIndex        =   28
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
            TabIndex        =   27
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
            TabIndex        =   26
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
            TabIndex        =   25
            Top             =   120
            Width           =   675
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   2985
         Left            =   180
         TabIndex        =   18
         Top             =   3150
         Width           =   11360
         Begin VB.CommandButton cmdAccLookUp 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   4140
            TabIndex        =   49
            Top             =   1635
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Index           =   1
            Left            =   4545
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   1275
            Width           =   6525
            _ExtentX        =   11509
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
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Index           =   0
            Left            =   4545
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   915
            Width           =   6525
            _ExtentX        =   11509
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
         Begin VB.CommandButton cmdAccLookUp 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   4140
            TabIndex        =   44
            Top             =   1275
            Width           =   375
         End
         Begin VB.CommandButton cmdAccLookUp 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   4140
            TabIndex        =   43
            Top             =   915
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Index           =   1
            Left            =   2700
            TabIndex        =   42
            Top             =   1275
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Index           =   0
            Left            =   2700
            TabIndex        =   41
            Top             =   915
            Width           =   1410
            _ExtentX        =   2487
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
         Begin VB.CommandButton cmdEditItem 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9750
            TabIndex        =   38
            Top             =   2310
            Width           =   1335
         End
         Begin VB.Frame Frame3 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   440
            Left            =   6915
            TabIndex        =   36
            Top             =   1965
            Width           =   2595
            Begin VB.OptionButton OptType_2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ไม่ต้องนำส่ง"
               Height          =   255
               Left            =   1230
               TabIndex        =   10
               Top             =   100
               Width           =   1185
            End
            Begin VB.OptionButton OptType_1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ต้องนำส่ง"
               Height          =   255
               Left            =   0
               TabIndex        =   9
               Top             =   100
               Value           =   -1  'True
               Width           =   1050
            End
         End
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   2700
            TabIndex        =   3
            Top             =   180
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   4785
            TabIndex        =   4
            Top             =   180
            Width           =   6285
            _ExtentX        =   11086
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
         Begin VB.OptionButton optVAT_2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ไม่คิด Vat"
            Height          =   255
            Left            =   3900
            TabIndex        =   8
            Top             =   2070
            Width           =   1095
         End
         Begin VB.OptionButton optVAT_1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "คิด Vat"
            Height          =   255
            Left            =   2700
            TabIndex        =   7
            Top             =   2070
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.CommandButton cmdAccount 
            Caption         =   "..."
            Height          =   315
            Left            =   4140
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   555
            Width           =   375
         End
         Begin VB.CheckBox ChkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   2700
            TabIndex        =   11
            Top             =   2430
            Value           =   1  'Checked
            Width           =   855
         End
         Begin EMS.SmartTextBox txtAccount_Name 
            Height          =   315
            Left            =   4545
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   555
            Width           =   6525
            _ExtentX        =   11509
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
         Begin EMS.SmartTextBox txtAccount_Code 
            Height          =   315
            Left            =   2700
            TabIndex        =   5
            Top             =   555
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Index           =   2
            Left            =   4545
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   1635
            Width           =   6525
            _ExtentX        =   11509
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
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Index           =   2
            Left            =   2700
            TabIndex        =   50
            Top             =   1635
            Width           =   1410
            _ExtentX        =   2487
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
         Begin VB.Label lblAccount3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าตอบแทนพนักงานเงินทุนฯ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   255
            TabIndex        =   51
            Top             =   1695
            Width           =   2355
         End
         Begin VB.Label lblA32Account 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าจ้างชั่วคราว"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1635
            TabIndex        =   47
            Top             =   615
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.Label lblAccount2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าครองชีพพิเศษ - ลูกจ้างชั่วคราว"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   255
            TabIndex        =   40
            Top             =   1335
            Width           =   2355
         End
         Begin VB.Label lblAccount1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าครองชีพพิเศษ - พนักงานเงินทุนฯ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   45
            TabIndex        =   39
            Top             =   975
            Width           =   2565
         End
         Begin VB.Label lblOption 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทการนำส่งเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5355
            TabIndex        =   35
            Top             =   2070
            Width           =   1485
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   2145
            TabIndex        =   33
            Top             =   2460
            Width           =   465
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงบัญชีที่รหัสบัญชีเงินทุนฯ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   780
            TabIndex        =   32
            Top             =   615
            Width           =   1830
         End
         Begin VB.Label lblName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อประเภทรายรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3480
            TabIndex        =   31
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสประเภทรายรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1305
            TabIndex        =   30
            Top             =   240
            Width           =   1305
         End
         Begin VB.Label lblTax 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทภาษี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1755
            TabIndex        =   29
            Top             =   2070
            Width           =   855
         End
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   720
         TabIndex        =   37
         Top             =   270
         Width           =   870
      End
      Begin VB.Label lblSort 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูลตาม"
         Height          =   195
         Left            =   3840
         TabIndex        =   34
         Top             =   240
         Width           =   1005
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   16
      Top             =   6700
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6700
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS504"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS504"
Private Const SCREEN_ID = "ACCS504"
Private Const TITLE_NAME = "ข้อมูลประเภทรายรับ"
Private Const A32_REVENUE_TYPE_CODE = "A32"
Private iMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mFromWarningPage As Boolean
Private mBudgetYear As String

Private Enum GCOL
   C_BUDGET_YEAR = 0
   C_REVENUE_TYPE_ID
   C_REVENUE_TYPE_CODE
   C_REVENUE_TYPE_NAME
   C_ACC_CODE_DISP
   C_VAT_TYPE
   C_SEND_FLAG
   C_STATUS
   
   '--- INVISIBLE COLUMNS ---
   
   C_CREATE_USER
   C_CREATE_DATE
   C_UPDATE_USER
   C_UPDATE_DATE
   
   C_ACC_ID
   C_ACC_CODE
   C_ACC_NAME
   
   C_ACC_ID1
   C_ACC_CODE1
   C_ACC_NAME1
   
   C_ACC_ID2
   C_ACC_CODE2
   C_ACC_NAME2
   
   C_ACC_ID3
   C_ACC_CODE3
   C_ACC_NAME3
   
   C_COUNT
End Enum

Private mAccID As String
Private mAccID_1 As String
Private mAccID_2 As String
Private mAccID_3 As String

Public Property Let P_FROM_WARNING_PAGE(pValue As Boolean)
   mFromWarningPage = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.name <> "txtYear" Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.listindex = 0
      End If
      If (TypeOf obj Is CheckBox) Then
         obj.value = vbChecked
      End If
   Next obj
   optVAT_2.value = True
   OptType_1.value = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If
      If TypeOf obj Is CheckBox Then
         obj.Enabled = pFlag
      End If
      If TypeOf obj Is ComboBox Then
         obj.Enabled = Not pFlag
      End If
      If TypeOf obj Is OptionButton Then
         obj.Enabled = pFlag
      End If
   Next
   cmdAccount.Enabled = pFlag
   If iMode = edit Then
      txtYear.Locked = True
   Else
      txtYear.Locked = False
   End If
   
   If iMode = edit Or iMode = Add Then
      txtCode.Enabled = False
      txtName.Enabled = False
   Else
      txtCode.Enabled = True
      txtName.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim outAccId As String
   Dim outAccCode As String
   Dim outAccName As String
   
   ValidateData = False
    
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtName.Enabled Then txtName.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtAccount_Code.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccount.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccount_Code.Enabled Then txtAccount_Code.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Trim$(txtAccount_Name.Text) = "" Then
      If Not GetAccountLookup(txtYear.Text, txtAccount_Code.Text, outAccId, outAccCode, outAccName) Then
         mLock.UnlockUI
         If txtAccount_Code.Visible And txtAccount_Code.Enabled Then
            txtAccount_Code.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      txtAccount_Code.Text = outAccCode
      txtAccount_Name.Text = outAccName
      mAccID = outAccId
   End If
   
   If Trim$(txtCode.Text) = A32_REVENUE_TYPE_CODE Then
      If Trim$(txtAccCode(0).Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblAccount1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode(0).Enabled Then txtAccCode(0).SetFocus
         GoTo BEFORE_EXIT
      ElseIf Trim$(txtAccName(0).Text) = "" Then
         If Not GetAccountLookup(txtYear.Text, txtAccCode(0).Text, outAccId, outAccCode, outAccName) Then
            mLock.UnlockUI
            If txtAccCode(0).Visible And txtAccCode(0).Enabled Then
               txtAccCode(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         txtAccName(0).Text = outAccCode
         txtAccName(0).Text = outAccName
         mAccID_1 = outAccId
      End If

      If Trim$(txtAccCode(1).Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblAccount2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode(1).Enabled Then txtAccCode(1).SetFocus
         GoTo BEFORE_EXIT
      ElseIf Trim$(txtAccName(1).Text) = "" Then
         If Not GetAccountLookup(txtYear.Text, txtAccCode(1).Text, outAccId, outAccCode, outAccName) Then
            mLock.UnlockUI
            If txtAccCode(1).Visible And txtAccCode(1).Enabled Then
               txtAccCode(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         txtAccName(1).Text = outAccCode
         txtAccName(1).Text = outAccName
         mAccID_2 = outAccId
      End If
      
      If Trim$(txtAccCode(2).Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblAccount3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode(2).Enabled Then txtAccCode(2).SetFocus
         GoTo BEFORE_EXIT
      ElseIf Trim$(txtAccName(2).Text) = "" Then
         If Not GetAccountLookup(txtYear.Text, txtAccCode(2).Text, outAccId, outAccCode, outAccName) Then
            mLock.UnlockUI
            If txtAccCode(2).Visible And txtAccCode(2).Enabled Then
               txtAccCode(2).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         txtAccName(2).Text = outAccCode
         txtAccName(2).Text = outAccName
         mAccID_3 = outAccId
      End If
      
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateGridData() As Boolean
On Error GoTo ErrHandle
   
   Dim strRevenueTypeID As String
   Dim strAccID As String
   Dim strVatType As String
   Dim strSendFlag As String
   Dim strStatus As String
   Dim i As Long
   
   ValidateGridData = False
   
   For i = 1 To mCArray.ItemCount
      strRevenueTypeID = mCArray(i, GCOL.C_REVENUE_TYPE_ID)
      strVatType = mCArray(i, GCOL.C_VAT_TYPE)
      strSendFlag = mCArray(i, GCOL.C_SEND_FLAG)
      strStatus = mCArray(i, GCOL.C_STATUS)
      
      strAccID = mCArray(i, GCOL.C_ACC_ID)
            
      If Len(strRevenueTypeID) = 0 Then
         MsgBox GetMsg(Missing_Data, "ประเภทรายรับ"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Enabled Then
            grdData.SetFocus
            grdData.row = i
         End If
         If txtCode.Enabled Then
            txtCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mCArray(i, GCOL.C_REVENUE_TYPE_CODE) = A32_REVENUE_TYPE_CODE Then
         If Len(mCArray(i, GCOL.C_ACC_ID)) = 0 Then
            MsgBox GetMsg(Missing_Data, lblA32Account.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If grdData.Enabled Then
               grdData.SetFocus
               grdData.row = i
            End If
         ElseIf Len(mCArray(i, GCOL.C_ACC_ID1)) = 0 Then
            MsgBox GetMsg(Missing_Data, lblAccount1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If grdData.Enabled Then
               grdData.SetFocus
               grdData.row = i
            End If
         ElseIf Len(mCArray(i, GCOL.C_ACC_ID2)) = 0 Then
            MsgBox GetMsg(Missing_Data, lblAccount2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If grdData.Enabled Then
               grdData.SetFocus
               grdData.row = i
            End If
         ElseIf Len(mCArray(i, GCOL.C_ACC_ID3)) = 0 Then
            MsgBox GetMsg(Missing_Data, lblAccount3.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If grdData.Enabled Then
               grdData.SetFocus
               grdData.row = i
            End If
         End If
      Else
         If Len(strAccID) = 0 Then
            MsgBox GetMsg(Missing_Data, lblAccount.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If grdData.Enabled Then
               grdData.SetFocus
               grdData.row = i
            End If
            If txtAccount_Code.Enabled Then
               txtAccount_Code.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Len(strVatType) = 0 Then
         MsgBox GetMsg(Missing_Data, lblTax.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Enabled Then
            grdData.SetFocus
            grdData.row = i
         End If
         If optVAT_1.Enabled Then
            optVAT_1.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(strSendFlag) = 0 Then
         MsgBox GetMsg(Missing_Data, lblOption.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Enabled Then
            grdData.SetFocus
            grdData.row = i
         End If
         If OptType_1.Enabled Then
            OptType_1.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(strStatus) = 0 Then
         MsgBox GetMsg(Missing_Data, lblStatus.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Enabled Then
            grdData.SetFocus
            grdData.row = i
         End If
         If ChkStatus.Enabled Then
            ChkStatus.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i
   
   ValidateGridData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateGrid", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row

   txtCode.Text = mCArray.data(i, GCOL.C_REVENUE_TYPE_CODE)
   txtName.Text = mCArray.data(i, GCOL.C_REVENUE_TYPE_NAME)
   
   
   txtAccount_Code.Text = mCArray.data(i, GCOL.C_ACC_CODE)
   txtAccount_Name.Text = mCArray.data(i, GCOL.C_ACC_NAME)
   mAccID = mCArray.data(i, GCOL.C_ACC_ID)
   
   txtAccCode(0).Text = mCArray.data(i, GCOL.C_ACC_CODE1)
   txtAccName(0).Text = mCArray.data(i, GCOL.C_ACC_NAME1)
   mAccID_1 = mCArray.data(i, GCOL.C_ACC_ID1)
   
   txtAccCode(1).Text = mCArray.data(i, GCOL.C_ACC_CODE2)
   txtAccName(1).Text = mCArray.data(i, GCOL.C_ACC_NAME2)
   mAccID_2 = mCArray.data(i, GCOL.C_ACC_ID2)
   
   txtAccCode(2).Text = mCArray.data(i, GCOL.C_ACC_CODE3)
   txtAccName(2).Text = mCArray.data(i, GCOL.C_ACC_NAME3)
   mAccID_3 = mCArray.data(i, GCOL.C_ACC_ID3)
      
   If iMode = Add Then
      If mCArray(i, GCOL.C_ACC_ID) = "" Then
         ChkStatus.value = 1
         optVAT_2.value = 1
         OptType_1.value = 1
      Else
         If mCArray.data(i, GCOL.C_VAT_TYPE) = ACTIVE_CODE Then
            optVAT_1.value = True
         Else
            optVAT_2.value = True
         End If
   
         If mCArray.data(i, GCOL.C_SEND_FLAG) = "ต้องนำส่ง" Then
            OptType_1.value = True
         Else
            OptType_2.value = True
         End If
         
         If mCArray(i, GCOL.C_STATUS) = ACTIVE_NAME Then
            ChkStatus.value = 1
         Else
            ChkStatus.value = 0
         End If
      End If
   Else
      If mCArray.data(i, GCOL.C_VAT_TYPE) = ACTIVE_CODE Then
         optVAT_1.value = True
      Else
         optVAT_2.value = True
      End If

      If mCArray.data(i, GCOL.C_SEND_FLAG) = "ต้องนำส่ง" Then
         OptType_1.value = True
      Else
         OptType_2.value = True
      End If
      
      If mCArray(i, GCOL.C_STATUS) = ACTIVE_NAME Then
         ChkStatus.value = 1
      Else
         ChkStatus.value = 0
      End If
      
   End If

   txtCreateUser.Text = mCArray.data(i, GCOL.C_CREATE_USER)
   txtCreateDate.Text = mCArray.data(i, GCOL.C_CREATE_DATE)
   txtUpdateUser.Text = mCArray.data(i, GCOL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray.data(i, GCOL.C_UPDATE_DATE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงประเภทรายรับ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทรายรับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทรายรับ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงบัญชีที่รหัสบัญชีเงินทุนฯ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทภาษี", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการนำส่งเงิน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   grdData.Columns(GCOL.C_BUDGET_YEAR + 1).Width = 0
   grdData.Columns(GCOL.C_REVENUE_TYPE_ID + 1).Width = 0
   grdData.Columns(GCOL.C_REVENUE_TYPE_CODE + 1).Width = 1590
   grdData.Columns(GCOL.C_REVENUE_TYPE_NAME + 1).Width = 4215
   grdData.Columns(GCOL.C_ACC_CODE_DISP + 1).Width = 2145
   grdData.Columns(GCOL.C_VAT_TYPE + 1).Width = 0
   grdData.Columns(GCOL.C_SEND_FLAG + 1).Width = 1785
   grdData.Columns(GCOL.C_STATUS + 1).Width = 930
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
'
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ByRef retCode As Long) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pdata() As String
   Dim i As Long
   Dim pCode As String
   Dim sBudgetYear As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   sBudgetYear = Trim$(txtYear.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT

   If cboSort.listindex = 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", 1) Then GoTo BEFORE_EXIT
   ElseIf cboSort.listindex = 1 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", 2) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A5_LstRevenueType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCode = val(gSaSc.SASDGetValue(rcode, "RET_CODE"))
   If retCode = RET_DATA_NOT_FOUND Then
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, rcode)
   Call cls.SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(GCOL.C_REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(GCOL.C_REVENUE_TYPE_CODE, "REVENUE_TYPE_CODE")
   Call cls.SetValue(GCOL.C_REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
   
   Call cls.SetValue(GCOL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(GCOL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(GCOL.C_ACC_NAME, "ACC_NAME")
   
   Call cls.SetValue(GCOL.C_ACC_ID1, "A32_ACC_ID1")
   Call cls.SetValue(GCOL.C_ACC_CODE1, "A32_ACC_CODE1")
   Call cls.SetValue(GCOL.C_ACC_NAME1, "A32_ACC_NAME1")
   
   Call cls.SetValue(GCOL.C_ACC_ID2, "A32_ACC_ID2")
   Call cls.SetValue(GCOL.C_ACC_CODE2, "A32_ACC_CODE2")
   Call cls.SetValue(GCOL.C_ACC_NAME2, "A32_ACC_NAME2")
   
   Call cls.SetValue(GCOL.C_ACC_ID3, "A32_ACC_ID3")
   Call cls.SetValue(GCOL.C_ACC_CODE3, "A32_ACC_CODE3")
   Call cls.SetValue(GCOL.C_ACC_NAME3, "A32_ACC_NAME3")
   
   Call cls.SetValue(GCOL.C_VAT_TYPE, "VAT_TYPE")
   Call cls.SetValue(GCOL.C_SEND_FLAG, "SEND_FLAG")
   Call cls.SetValue(GCOL.C_STATUS, "STATUS")
   Call cls.SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(GCOL.C_CREATE_DATE, "CREATE_DATETIME")
   Call cls.SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(GCOL.C_UPDATE_DATE, "UPDATE_DATETIME")
   
   ReDim pdata(GCOL.C_COUNT)

   For i = 0 To RowCount - 1
      pdata(GCOL.C_BUDGET_YEAR) = cls.GetValue(GCOL.C_BUDGET_YEAR)
      pdata(GCOL.C_REVENUE_TYPE_ID) = cls.GetValue(GCOL.C_REVENUE_TYPE_ID)
      pdata(GCOL.C_REVENUE_TYPE_CODE) = cls.GetValue(GCOL.C_REVENUE_TYPE_CODE)
      pdata(GCOL.C_REVENUE_TYPE_NAME) = cls.GetValue(GCOL.C_REVENUE_TYPE_NAME)
            
      '#################### ACC_IDx ####################
      pdata(GCOL.C_ACC_ID) = cls.GetValue(GCOL.C_ACC_ID)
      pdata(GCOL.C_ACC_CODE) = cls.GetValue(GCOL.C_ACC_CODE)
      pdata(GCOL.C_ACC_NAME) = cls.GetValue(GCOL.C_ACC_NAME)

      pdata(GCOL.C_ACC_ID1) = cls.GetValue(GCOL.C_ACC_ID1)
      pdata(GCOL.C_ACC_CODE1) = cls.GetValue(GCOL.C_ACC_CODE1)
      pdata(GCOL.C_ACC_NAME1) = cls.GetValue(GCOL.C_ACC_NAME1)

      pdata(GCOL.C_ACC_ID2) = cls.GetValue(GCOL.C_ACC_ID2)
      pdata(GCOL.C_ACC_CODE2) = cls.GetValue(GCOL.C_ACC_CODE2)
      pdata(GCOL.C_ACC_NAME2) = cls.GetValue(GCOL.C_ACC_NAME2)
 
      pdata(GCOL.C_ACC_ID3) = cls.GetValue(GCOL.C_ACC_ID3)
      pdata(GCOL.C_ACC_CODE3) = cls.GetValue(GCOL.C_ACC_CODE3)
      pdata(GCOL.C_ACC_NAME3) = cls.GetValue(GCOL.C_ACC_NAME3)
      
      'หากมีข้อมูล A32_ACC_ID1 และ A32_ACC_ID2 ซึ่งปกติจะมาพร้อมกันให้นำมา แสดงต่อกันไปใน Grid
      pdata(GCOL.C_ACC_CODE_DISP) = pdata(GCOL.C_ACC_CODE)
      If Len(pdata(GCOL.C_ACC_CODE1)) > 0 Or Len(pdata(GCOL.C_ACC_CODE2)) > 0 Or Len(pdata(GCOL.C_ACC_CODE3)) > 0 Then
         pdata(GCOL.C_ACC_CODE_DISP) = pdata(GCOL.C_ACC_CODE_DISP) & ", " & pdata(GCOL.C_ACC_CODE1) & ", " & _
                                                                                   pdata(GCOL.C_ACC_CODE2) & ", " & pdata(GCOL.C_ACC_CODE3)
      End If
      '####################   END   ####################
      
      pdata(GCOL.C_VAT_TYPE) = cls.GetValue(GCOL.C_VAT_TYPE)
      
      pdata(GCOL.C_SEND_FLAG) = cls.GetValue(GCOL.C_SEND_FLAG)
      If pdata(GCOL.C_SEND_FLAG) = ACTIVE_CODE Then
         pdata(GCOL.C_SEND_FLAG) = "ต้องนำส่ง"
      Else
         pdata(GCOL.C_SEND_FLAG) = "ไม่ต้องนำส่ง"
      End If
      
      pdata(GCOL.C_STATUS) = cls.GetValue(GCOL.C_STATUS)
      If pdata(GCOL.C_STATUS) = ACTIVE_CODE Then
         pdata(GCOL.C_STATUS) = ACTIVE_NAME
      Else
         pdata(GCOL.C_STATUS) = CANCEL_NAME
      End If

      pdata(GCOL.C_CREATE_USER) = cls.GetValue(GCOL.C_CREATE_USER)
      pdata(GCOL.C_CREATE_DATE) = modDate.ThaiDate(cls.GetValue(GCOL.C_CREATE_DATE))
      pdata(GCOL.C_UPDATE_USER) = Trim$(cls.GetValue(GCOL.C_UPDATE_USER))
      pdata(GCOL.C_UPDATE_DATE) = modDate.ThaiDate(cls.GetValue(GCOL.C_UPDATE_DATE))
      mCArray.Add pdata
   Next i


   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub LoadComboData()
On Error GoTo ErrHandle

   cboSort.Clear
   cboSort.AddItem ("รหัสประเภทรายรับ")
   cboSort.AddItem ("ชื่อประเภทรายรับ")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Sub

Private Sub SetMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case mode
      Case Initial
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         
         cmdSave.Visible = False
         cmdSave.Enabled = False
         
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         
         cmdExit.Visible = True
         cmdExit.Enabled = True
         
         grdData.Enabled = True
         
         cmdEditItem.Visible = False
         cmdEditItem.Enabled = False
      
         Call SetModeExtendAcc(False)
      
      Case Add
         
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         
         cmdSave.Visible = True
         cmdSave.Enabled = True
         
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         cmdExit.Visible = False
         cmdExit.Enabled = False
         
         grdData.Enabled = True
         
         cmdEditItem.Visible = True
         cmdEditItem.Enabled = True
         
         Call SetModeExtendAcc(True)
      
      Case edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         
         cmdSave.Visible = True
         cmdSave.Enabled = True
         
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         cmdExit.Visible = False
         cmdExit.Enabled = False
         
         grdData.Enabled = False
         
         cmdEditItem.Visible = False
         cmdEditItem.Enabled = False
         
         Call SetModeExtendAcc(True)
         
      Case Ready
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         
         cmdSave.Visible = False
         cmdSave.Enabled = False
         
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         
         cmdExit.Visible = True
         cmdExit.Enabled = True
         
         grdData.Enabled = True
         
         cmdEditItem.Visible = False
         cmdEditItem.Enabled = False
         
         Call SetModeExtendAcc(False)
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   Err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeExtendAcc(pdata As Boolean)
On Error GoTo ErrHandle
Dim iLoop As Integer
Dim gRow As Integer

   gRow = grdData.row

   If gRow <= 0 Then
      GoTo BEFORE_EXIT
   End If

   If mCArray(gRow, GCOL.C_REVENUE_TYPE_CODE) = A32_REVENUE_TYPE_CODE Then
      For iLoop = 0 To txtAccCode.count - 1
         txtAccCode(iLoop).Enabled = pdata
         cmdAccLookUp(iLoop).Enabled = pdata
      Next iLoop
   Else
      For iLoop = 0 To txtAccCode.count - 1
         txtAccCode(iLoop).Enabled = False
         cmdAccLookUp(iLoop).Enabled = False
      Next iLoop
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeExtendAcc")
   Err.Raise gErrhandler.LastErrNo, "SetModeExtendAcc", gErrhandler.LastErrMsg
End Sub

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long

   Dim sBudgetYear As String
   Dim sRevenueTypeID As String
   Dim sVatType As String
   Dim sSendFlag As String
   Dim sStatus As String
   Dim sOrg_ID As String
   
   Dim sAccId As String
   Dim sAccId1 As String
   Dim sAccId2 As String
   Dim sAccId3 As String
   
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String

   SaveData = False

   sBudgetYear = Trim$(txtYear.Text)
   sOrg_ID = gUser.ORG_ID

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      
      For i = 1 To mCArray.ItemCount
         sRevenueTypeID = mCArray.data(i, GCOL.C_REVENUE_TYPE_ID)
         sVatType = mCArray(i, GCOL.C_VAT_TYPE)
         sSendFlag = EncodeSendFlag(mCArray(i, GCOL.C_SEND_FLAG))
         sStatus = EncodeStatus(mCArray(i, GCOL.C_STATUS))
         
         sAccId = mCArray.data(i, GCOL.C_ACC_ID)
         sAccId1 = mCArray.data(i, GCOL.C_ACC_ID1)
         sAccId2 = mCArray.data(i, GCOL.C_ACC_ID2)
         sAccId3 = mCArray.data(i, GCOL.C_ACC_ID3)
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "REVENUE_TYPE_ID", sRevenueTypeID, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_TYPE", sVatType, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_FLAG", sSendFlag, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "STATUS", sStatus, i - 1) Then GoTo BEFORE_EXIT
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", sAccId, i - 1) Then GoTo BEFORE_EXIT
         If Len(sAccId1) > 0 And Len(sAccId2) > 0 And Len(sAccId3) > 0 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "A32_ACC_ID1", sAccId1, i - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "A32_ACC_ID2", sAccId2, i - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "A32_ACC_ID3", sAccId3, i - 1) Then GoTo BEFORE_EXIT
         End If
         
      Next i
      
      If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", Trim$(str(mCArray.ItemCount))) Then GoTo BEFORE_EXIT
      
      If Not modUtil.CallService(gSaSc, "A5_InsRevenueType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
   Else: iMode = edit
      sRevenueTypeID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), GCOL.C_REVENUE_TYPE_ID))
      sAccId = mAccID
      sAccId1 = mAccID_1
      sAccId2 = mAccID_2
      sAccId3 = mAccID_3
      
      If optVAT_1.value Then
         sVatType = ACTIVE_CODE
      Else
         sVatType = CANCEL_CODE
      End If
      
      If OptType_1.value Then
         sSendFlag = ACTIVE_CODE
      Else
         sSendFlag = CANCEL_CODE
      End If
      If ChkStatus.value = 0 Then
         sStatus = CANCEL_CODE
      Else
         sStatus = ACTIVE_CODE
      End If
      
      If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", sRevenueTypeID) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", sAccId) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "A32_ACC_ID1", sAccId1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "A32_ACC_ID2", sAccId2) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "A32_ACC_ID3", sAccId3) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, pSASD, "VAT_TYPE", sVatType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", sSendFlag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
      
      If Not modUtil.CallService(gSaSc, "A5_UpdRevenueType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Sub cboSort_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Len(Trim$(txtYear.Text)) <> 4 Then
      If Trim$(txtYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccLookUp_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS522
   frm.gOPTION_STATUS = True
   frm.BUDGET_YEAR = txtYear.Text
   frm.gSRH_FLAG = "Y"
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then
      GoTo BEFORE_EXIT
   End If
   
   txtAccCode(Index).Text = frm.gAcc_code
   txtAccName(Index).Text = frm.gAcc_name
   
   If Index = 0 Then
      mAccID_1 = frm.gAcc_id
   ElseIf Index = 1 Then
      mAccID_2 = frm.gAcc_id
   Else
      mAccID_3 = frm.gAcc_id
   End If
   
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccLookUp_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS522
   frm.gOPTION_STATUS = True
   frm.BUDGET_YEAR = txtYear.Text
   frm.gSRH_FLAG = "Y"
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then
      GoTo BEFORE_EXIT
   End If
   
   txtAccount_Code.Text = frm.gAcc_code
   txtAccount_Name.Text = frm.gAcc_name
   mAccID = frm.gAcc_id
   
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

Private Sub cmdEditItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim strVatType As String
   Dim strSendFlag As String
   Dim strStatus As String
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdData.row, GCOL.C_ACC_ID) = mAccID
   mCArray(grdData.row, GCOL.C_ACC_CODE) = txtAccount_Code.Text
   mCArray(grdData.row, GCOL.C_ACC_NAME) = txtAccount_Name.Text
   
   mCArray(grdData.row, GCOL.C_ACC_ID1) = mAccID_1
   mCArray(grdData.row, GCOL.C_ACC_CODE1) = txtAccCode(0).Text
   mCArray(grdData.row, GCOL.C_ACC_NAME1) = txtAccName(0).Text
   
   mCArray(grdData.row, GCOL.C_ACC_ID2) = mAccID_2
   mCArray(grdData.row, GCOL.C_ACC_CODE2) = txtAccCode(1).Text
   mCArray(grdData.row, GCOL.C_ACC_NAME2) = txtAccName(1).Text
   
   mCArray(grdData.row, GCOL.C_ACC_ID3) = mAccID_3
   mCArray(grdData.row, GCOL.C_ACC_CODE3) = txtAccCode(2).Text
   mCArray(grdData.row, GCOL.C_ACC_NAME3) = txtAccName(2).Text
   
   If Not mAccID_1 = "" And Not mAccID_2 = "" And Not mAccID_3 = "" Then
      mCArray(grdData.row, GCOL.C_ACC_CODE_DISP) = txtAccount_Code.Text & ", " & txtAccCode(0).Text & ", " & _
                                                                                                                txtAccCode(1).Text & ", " & txtAccCode(2).Text
   Else
      mCArray(grdData.row, GCOL.C_ACC_CODE_DISP) = txtAccount_Code.Text
   End If
      
   If optVAT_1.value Then
      strVatType = ACTIVE_CODE
   Else
      strVatType = CANCEL_CODE
   End If
   
   If OptType_1.value Then
      strSendFlag = DecodeSendFlag(ACTIVE_CODE)
   Else
      strSendFlag = DecodeSendFlag(CANCEL_CODE)
   End If
   
   If ChkStatus.value = 0 Then
      strStatus = DecodeStatus(CANCEL_CODE)
   Else
      strStatus = DecodeStatus(ACTIVE_CODE)
   End If
   
   mCArray(grdData.row, GCOL.C_VAT_TYPE) = strVatType
   mCArray(grdData.row, GCOL.C_SEND_FLAG) = strSendFlag
   mCArray(grdData.row, GCOL.C_STATUS) = strStatus
   
   Call mCGridEX.RefreshRowIndex(grdData.row)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitControlProperty()
On Error GoTo ErrHandle
Dim tabIndex As Integer
Dim i As Integer

   Call SetSmartTextBoxProperty(txtYear, tabIndex, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
   Call SetCtrlProperty(cboSort, tabIndex)
   
   Call SetCtrlProperty(grdData, tabIndex)
   
   Call SetSmartTextBoxProperty(txtCode, tabIndex, , , , Align_Center)
   Call SetSmartTextBoxProperty(txtName, tabIndex)
   
   Call SetSmartTextBoxProperty(txtAccount_Code, tabIndex, , , , Align_Center)
   Call SetCtrlProperty(cmdAccount, tabIndex)
   Call SetSmartTextBoxProperty(txtAccount_Name, tabIndex, True)
   
   For i = 0 To txtAccCode.count - 1
      Call SetSmartTextBoxProperty(txtAccCode(i), tabIndex, , , , Align_Center)
      Call SetCtrlProperty(cmdAccLookUp(i), tabIndex)
      Call SetSmartTextBoxProperty(txtAccName(i), tabIndex, True)
   Next i
   
   Call SetCtrlProperty(optVAT_1, tabIndex)
   Call SetCtrlProperty(optVAT_2, tabIndex)
   Call SetCtrlProperty(OptType_1, tabIndex)
   Call SetCtrlProperty(OptType_2, tabIndex)
   
   Call SetCtrlProperty(ChkStatus, tabIndex)
   
   Call SetCtrlProperty(cmdEditItem, tabIndex)

   Call SetCtrlProperty(cmdAdd, tabIndex)
   Call SetCtrlProperty(cmdEdit, tabIndex)
   
   Call SetCtrlProperty(cmdSave, tabIndex)
   Call SetCtrlProperty(cmdCancel, tabIndex)
   
   Call SetCtrlProperty(cmdExit, tabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "PROCESS"
   cmdEdit.tag = "EDIT"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   Call InitControlProperty

   If Not grdData.ItemCount > 0 Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetControl(False)
   Call SetMode(iMode)
   
   Call ClearField
   
   cmdAdd.Visible = False
   cmdAdd.Enabled = False
   txtYear.Text = gUser.Default_Budget_Year
   
   If mFromWarningPage Then
      txtYear.Text = mBudgetYear
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   End If
   
   cboSort.listindex = 0
   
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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If mFromWarningPage Then
        frmACCS531.ReloadData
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS504 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle

   If iMode <> Add Then
      GoTo BEFORE_EXIT
   End If
   
   If txtAccount_Code.Visible And txtAccount_Code.Enabled Then
      txtAccount_Code.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtCode.Text = mCArray(grdData.row, GCOL.C_REVENUE_TYPE_CODE)
   txtName.Text = mCArray(grdData.row, GCOL.C_REVENUE_TYPE_NAME)
   
   txtAccount_Code.Text = mCArray(grdData.row, GCOL.C_ACC_CODE)
   txtAccount_Name.Text = mCArray(grdData.row, GCOL.C_ACC_NAME)
   mAccID = mCArray(grdData.row, GCOL.C_ACC_ID)
   
   txtAccCode(0).Text = mCArray(grdData.row, GCOL.C_ACC_CODE1)
   txtAccName(0).Text = mCArray(grdData.row, GCOL.C_ACC_NAME1)
   mAccID_1 = mCArray(grdData.row, GCOL.C_ACC_ID1)
   
   txtAccCode(1).Text = mCArray(grdData.row, GCOL.C_ACC_CODE2)
   txtAccName(1).Text = mCArray(grdData.row, GCOL.C_ACC_NAME2)
   mAccID_2 = mCArray(grdData.row, GCOL.C_ACC_ID2)
   
   txtAccCode(2).Text = mCArray(grdData.row, GCOL.C_ACC_CODE3)
   txtAccName(2).Text = mCArray(grdData.row, GCOL.C_ACC_NAME3)
   mAccID_3 = mCArray(grdData.row, GCOL.C_ACC_ID3)
   
   Call SetModeExtendAcc(True)
   
   If txtCode.Text = A32_REVENUE_TYPE_CODE Then
      lblA32Account.Visible = True
      lblAccount.Visible = False
   Else
      lblA32Account.Visible = False
      lblAccount.Visible = True
   End If
   
   If iMode = Add Then
      If mCArray(grdData.row, GCOL.C_ACC_ID) = "" Then
         ChkStatus.value = 1
         optVAT_2.value = 1
      
         If mCArray(grdData.row, GCOL.C_SEND_FLAG) = "ไม่ต้องนำส่ง" Then
            OptType_2.value = True
         Else
            OptType_1.value = True
         End If
   
      Else
         If mCArray(grdData.row, GCOL.C_VAT_TYPE) = ACTIVE_CODE Then
            optVAT_1.value = True
         Else
            optVAT_2.value = True
         End If
   
         If mCArray(grdData.row, GCOL.C_SEND_FLAG) = "ไม่ต้องนำส่ง" Then
            OptType_2.value = True
         Else
            OptType_1.value = True
         End If
   
         If mCArray(grdData.row, GCOL.C_STATUS) = ACTIVE_NAME Then
            ChkStatus.value = 1
         Else
            ChkStatus.value = 0
         End If
      End If
   Else
      If mCArray(grdData.row, GCOL.C_VAT_TYPE) = ACTIVE_CODE Then
         optVAT_1.value = True
      Else
         optVAT_2.value = True
      End If
   
      If mCArray(grdData.row, GCOL.C_SEND_FLAG) = "ไม่ต้องนำส่ง" Then
         OptType_2.value = True
      Else
         OptType_1.value = True
      End If
   
      If mCArray(grdData.row, GCOL.C_STATUS) = ACTIVE_NAME Then
         ChkStatus.value = 1
      Else
         ChkStatus.value = 0
      End If
   End If

   txtCreateUser.Text = mCArray(grdData.row, GCOL.C_CREATE_USER)
   txtCreateDate.Text = mCArray(grdData.row, GCOL.C_CREATE_DATE)
   txtUpdateUser.Text = mCArray(grdData.row, GCOL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray(grdData.row, GCOL.C_UPDATE_DATE)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtAccName(Index).Text = ""
   If Index = 0 Then
      mAccID_1 = ""
   ElseIf Index = 1 Then
      mAccID_2 = ""
   Else
      mAccID_3 = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAccName(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim outAccId As String
   Dim outAccCode As String
   Dim outAccName As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetAccountLookup(txtYear.Text, txtAccCode(Index).Text, outAccId, outAccCode, outAccName, , "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   txtAccCode(Index).Text = outAccCode
   txtAccName(Index).Text = outAccName
    If Index = 0 Then
      mAccID_1 = outAccId
   ElseIf Index = 1 Then
      mAccID_2 = outAccId
   Else
      mAccID_3 = outAccId
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccount_Code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAccount_Code)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccount_Code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim outAccId As String
   Dim outAccCode As String
   Dim outAccName As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetAccountLookup(txtYear.Text, txtAccount_Code.Text, outAccId, outAccCode, outAccName, , "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   txtAccount_Code.Text = outAccCode
   txtAccount_Name.Text = outAccName
   mAccID = outAccId
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode <> edit Then
      If grdData.RowCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      
      Call ClearField
      Call SetMode(Initial)
      cmdAdd.Visible = False
      cmdAdd.Enabled = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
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

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   Dim sMsg As String
   Dim retCode As Long
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> "13" Then GoTo BEFORE_EXIT

   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
      
         sMsg = "ยังไม่มีการจัดทำข้อมูลประเภทรายรับของปีงบประมาณ " & Trim$(txtYear.Text) & " ต้องการจัดทำหรือไม่"
         If MsgBox(sMsg, vbYesNo + vbQuestion + vbDefaultButton1, MSG_TITLE_QUESTION) = vbNo Then
            cmdAdd.Visible = False
            cmdAdd.Enabled = False
            GoTo BEFORE_EXIT
         Else
            cmdAdd.Visible = True
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            GoTo BEFORE_EXIT
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call SetControl(False)

   If grdData.ItemCount > 0 Then
      If iMode = edit Then
         iMode = edit
      Else
         iMode = Ready
      End If
   Else
      iMode = Initial
   End If
   
   Call SetMode(iMode)

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyDown")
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
      iMode = Initial
      mCArray.Clear
      mCGridEX.Rebind
      Call ClearField
      cmdAdd.Visible = False
      
   ElseIf iMode = edit Then
      iMode = Ready
   End If
   
   Call SetControl(False)
   Call SetMode(iMode)

   Call SetFocusGrid
      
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Dim sYear As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   
   sYear = txtYear.Text
   If Not PrepareRevenueType Then GoTo BEFORE_EXIT
   Call SetControl(True)
   Call SetMode(iMode)
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   
   Call SetControl(True)
   Call SetMode(iMode)

   mLock.UnlockUI
   If txtAccount_Code.Enabled Then txtAccount_Code.SetFocus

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim str As String
   
   If iMode = Add Then
      If Not ValidateGridData Then
         GoTo BEFORE_EXIT
      End If
   ElseIf iMode = edit Then
      str = mCArray(grdData.row, GCOL.C_REVENUE_TYPE_ID)
      If Not ValidateData Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   grdData.row = mCArray.FindPattern(GCOL.C_REVENUE_TYPE_ID, str)
   
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(iMode)
      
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

Private Sub txtAccount_Code_Change()
On Error GoTo ErrHandle

   txtAccount_Name.Text = ""
   mAccID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function PrepareRevenueType() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData

   PrepareRevenueType = False
   
   strServiceName = "A5_PrepereRevenueType"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", txtYear.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
      Call .SetValue(GCOL.C_REVENUE_TYPE_CODE, "REVENUE_TYPE_CODE")
      Call .SetValue(GCOL.C_REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
      
      Call .SetValue(GCOL.C_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL.C_ACC_CODE, "ACC_CODE")
      Call .SetValue(GCOL.C_ACC_NAME, "ACC_NAME")
      
      Call .SetValue(GCOL.C_ACC_ID1, "A32_ACC_ID1")
      Call .SetValue(GCOL.C_ACC_CODE1, "A32_ACC_CODE1")
      Call .SetValue(GCOL.C_ACC_NAME1, "A32_ACC_NAME1")
      
      Call .SetValue(GCOL.C_ACC_ID2, "A32_ACC_ID2")
      Call .SetValue(GCOL.C_ACC_CODE2, "A32_ACC_CODE2")
      Call .SetValue(GCOL.C_ACC_NAME2, "A32_ACC_NAME2")
      
      Call .SetValue(GCOL.C_ACC_ID3, "A32_ACC_ID3")
      Call .SetValue(GCOL.C_ACC_CODE3, "A32_ACC_CODE3")
      Call .SetValue(GCOL.C_ACC_NAME3, "A32_ACC_NAME3")
      
      Call .SetValue(GCOL.C_VAT_TYPE, "VAT_TYPE")
      Call .SetValue(GCOL.C_SEND_FLAG, "SEND_FLAG")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
   
      For i = 1 To lngRowCount
         strData(GCOL.C_BUDGET_YEAR) = txtYear.Text
         strData(GCOL.C_REVENUE_TYPE_ID) = .GetValue(GCOL.C_REVENUE_TYPE_ID)
         strData(GCOL.C_REVENUE_TYPE_CODE) = .GetValue(GCOL.C_REVENUE_TYPE_CODE)
         strData(GCOL.C_REVENUE_TYPE_NAME) = .GetValue(GCOL.C_REVENUE_TYPE_NAME)
         strData(GCOL.C_VAT_TYPE) = .GetValue(GCOL.C_VAT_TYPE)
         
         strData(GCOL.C_ACC_ID) = .GetValue(GCOL.C_ACC_ID)
         strData(GCOL.C_ACC_CODE) = .GetValue(GCOL.C_ACC_CODE)
         strData(GCOL.C_ACC_NAME) = .GetValue(GCOL.C_ACC_NAME)
         
         strData(GCOL.C_ACC_ID1) = .GetValue(GCOL.C_ACC_ID1)
         strData(GCOL.C_ACC_CODE1) = .GetValue(GCOL.C_ACC_CODE1)
         strData(GCOL.C_ACC_NAME1) = .GetValue(GCOL.C_ACC_NAME1)
         
         strData(GCOL.C_ACC_ID2) = .GetValue(GCOL.C_ACC_ID2)
         strData(GCOL.C_ACC_CODE2) = .GetValue(GCOL.C_ACC_CODE2)
         strData(GCOL.C_ACC_NAME2) = .GetValue(GCOL.C_ACC_NAME2)
         
         strData(GCOL.C_ACC_ID3) = .GetValue(GCOL.C_ACC_ID3)
         strData(GCOL.C_ACC_CODE3) = .GetValue(GCOL.C_ACC_CODE3)
         strData(GCOL.C_ACC_NAME3) = .GetValue(GCOL.C_ACC_NAME3)
         
         strData(GCOL.C_SEND_FLAG) = .GetValue(GCOL.C_SEND_FLAG)
         If strData(GCOL.C_SEND_FLAG) = ACTIVE_CODE Then
            strData(GCOL.C_SEND_FLAG) = "ต้องนำส่ง"
         Else
            strData(GCOL.C_SEND_FLAG) = "ไม่ต้องนำส่ง"
         End If
         
         strData(GCOL.C_STATUS) = .GetValue(GCOL.C_STATUS)
         If strData(GCOL.C_STATUS) = ACTIVE_CODE Then
            strData(GCOL.C_STATUS) = ACTIVE_NAME
         Else
            strData(GCOL.C_STATUS) = CANCEL_NAME
         End If
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   PrepareRevenueType = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "PrepareRevenueType")
   Err.Raise gErrhandler.LastErrNo, "PrepareRevenueType", gErrhandler.LastErrMsg
End Function

Private Function EncodeVatType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeVatType")
   Err.Raise gErrhandler.LastErrNo, "EncodeVatType", gErrhandler.LastErrMsg
End Function

Private Function DecodeVatType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeVatType")
   Err.Raise gErrhandler.LastErrNo, "DecodeVatType", gErrhandler.LastErrMsg
End Function

Private Function EncodeSendFlag(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case "ต้องนำส่ง"
         EncodeSendFlag = ACTIVE_CODE
      Case "ไม่ต้องนำส่ง"
         EncodeSendFlag = CANCEL_CODE
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeSendFlag")
   Err.Raise gErrhandler.LastErrNo, "EncodeSendFlag", gErrhandler.LastErrMsg
End Function

Private Function DecodeSendFlag(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case ACTIVE_CODE
         DecodeSendFlag = "ต้องนำส่ง"
      Case CANCEL_CODE
         DecodeSendFlag = "ไม่ต้องนำส่ง"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeSendFlag")
   Err.Raise gErrhandler.LastErrNo, "DecodeSendFlag", gErrhandler.LastErrMsg
End Function

Private Function EncodeStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case ACTIVE_NAME
         EncodeStatus = ACTIVE_CODE
      Case CANCEL_NAME
         EncodeStatus = CANCEL_CODE
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeStatus(value As String) As String
On Error GoTo ErrHandle
      
   Select Case value
      Case ACTIVE_CODE
         DecodeStatus = ACTIVE_NAME
      Case CANCEL_CODE
         DecodeStatus = CANCEL_NAME
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeStatus", gErrhandler.LastErrMsg
End Function
