VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS331 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "EMSS331"
   ClientHeight    =   7035
   ClientLeft      =   1950
   ClientTop       =   1410
   ClientWidth     =   11670
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   11670
   ShowInTaskbar   =   0   'False
   Begin VB.Frame frmHead 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   1095
      Left            =   0
      TabIndex        =   43
      Top             =   0
      Width           =   11625
      Begin VB.ComboBox cboServiceCar 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2130
         TabIndex        =   3
         Text            =   "cboServiceCar"
         Top             =   770
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.CommandButton cmdP608 
         Caption         =   "..."
         Height          =   300
         Left            =   11010
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   60
         Width           =   300
      End
      Begin VB.ComboBox cboServiceSelect 
         Height          =   315
         Left            =   2130
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   420
         Width           =   2295
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   10200
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   390
         Width           =   300
      End
      Begin EMS.SmartTextBox txtP608 
         Height          =   315
         Left            =   8910
         TabIndex        =   0
         Top             =   60
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2790
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   60
         Width           =   4065
         _ExtentX        =   7170
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   2130
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   60
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "000-00"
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
         Left            =   8910
         TabIndex        =   4
         Top             =   390
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboOrderName 
         Height          =   315
         Left            =   8910
         TabIndex        =   56
         Top             =   780
         Width           =   2700
         _ExtentX        =   4763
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
      Begin VB.Label lblFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลผู้สร้าง จาก"
         Height          =   195
         Left            =   75
         TabIndex        =   50
         Top             =   60
         Width           =   2010
      End
      Begin VB.Label lblTo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึงหน่วยบริการ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   750
         TabIndex        =   49
         Top             =   420
         Width           =   1335
      End
      Begin VB.Label lblP608 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   8220
         TabIndex        =   48
         Top             =   60
         Width           =   615
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   8220
         TabIndex        =   47
         Top             =   420
         Width           =   615
      End
      Begin VB.Label lblServiceCar 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขรถบริการ"
         Height          =   255
         Left            =   750
         TabIndex        =   46
         Top             =   780
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label lblMan1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สั่งบริการ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   7980
         TabIndex        =   45
         Top             =   780
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdSD123 
      Caption         =   "รายละเอียดการบริการ"
      Height          =   300
      Left            =   6600
      TabIndex        =   25
      Top             =   6600
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4995
      Left            =   60
      TabIndex        =   29
      Top             =   1140
      Width           =   11535
      Begin GridEX20.GridEX grdRec 
         Height          =   2865
         Left            =   120
         TabIndex        =   6
         Top             =   180
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   5054
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS331.frx":0000
         FormatStyle(2)  =   "frmEMSS331.frx":015C
         FormatStyle(3)  =   "frmEMSS331.frx":020C
         FormatStyle(4)  =   "frmEMSS331.frx":02C0
         FormatStyle(5)  =   "frmEMSS331.frx":0398
         FormatStyle(6)  =   "frmEMSS331.frx":0450
         FormatStyle(7)  =   "frmEMSS331.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS331.frx":0550
      End
      Begin VB.Frame fraEdit 
         BackColor       =   &H00FFFFFF&
         Height          =   1935
         Left            =   120
         TabIndex        =   38
         Top             =   3000
         Width           =   11295
         Begin EMS.SmartTextBox txtLubricateCycle 
            Height          =   315
            Left            =   6180
            TabIndex        =   9
            Top             =   225
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   6
            MaxValue        =   999999999
            MaxLength       =   11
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
         Begin VB.CommandButton cmdMachineBrandID 
            Caption         =   "..."
            Height          =   300
            Left            =   3360
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   240
            Width           =   300
         End
         Begin VB.CommandButton cmdDelRec 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   19
            Top             =   960
            Width           =   1185
         End
         Begin EMS.SmartTextBox txtObstacle 
            Height          =   525
            Left            =   1680
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1310
            Width           =   8295
            _ExtentX        =   14631
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtMeterDefine 
            Height          =   315
            Left            =   1680
            TabIndex        =   12
            Top             =   945
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   6
            MaxValue        =   999999999
            MaxLength       =   11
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
         Begin EMS.SmartTextBox txtMeterActual 
            Height          =   315
            Left            =   6180
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   945
            Width           =   2265
            _ExtentX        =   3995
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   6
            MaxValue        =   999999999
            MaxLength       =   11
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
         Begin EMS.SmartTextBox txtServiceCode 
            Height          =   315
            Left            =   1680
            TabIndex        =   10
            Top             =   585
            Width           =   465
            _ExtentX        =   820
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox mskMachineNo 
            Height          =   300
            Left            =   1680
            TabIndex        =   7
            Top             =   240
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   18
            Mask            =   "##-#####-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtModeCode 
            Height          =   315
            Left            =   6180
            TabIndex        =   11
            Top             =   585
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin VB.CommandButton cmdAddRec 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   17
            Top             =   240
            Width           =   1185
         End
         Begin VB.CommandButton cmdEditRec 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   18
            Top             =   600
            Width           =   1185
         End
         Begin VB.CommandButton cmdCancelRec 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   16
            Top             =   600
            Width           =   1185
         End
         Begin VB.CommandButton cmdOKRec 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   15
            Top             =   240
            Width           =   1185
         End
         Begin VB.Label lblSpDesc 
            BackStyle       =   0  'Transparent
            Caption         =   "กม. / วัน / ชม."
            Height          =   195
            Left            =   2850
            TabIndex        =   55
            Top             =   960
            Width           =   1050
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รอบบริการหล่อลื่น"
            Height          =   255
            Left            =   4020
            TabIndex        =   54
            Top             =   270
            Width           =   2115
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสรูปแบบบริการหล่อลื่น"
            Height          =   255
            Left            =   4020
            TabIndex        =   53
            Top             =   630
            Width           =   2115
         End
         Begin VB.Label lblMachineID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   60
            TabIndex        =   52
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสบริการ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   720
            TabIndex        =   42
            Top             =   600
            Width           =   915
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "มิเตอร์ครบกำหนด"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   60
            TabIndex        =   41
            Top             =   950
            Width           =   1575
         End
         Begin VB.Label lblNote 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชี้แจงอุปสรรคโดยย่อ"
            Height          =   375
            Left            =   180
            TabIndex        =   40
            Top             =   1310
            Width           =   1455
         End
         Begin VB.Label lblMeterWhenService 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "มิเตอร์ที่บริการ"
            Height          =   255
            Left            =   4560
            TabIndex        =   39
            Top             =   950
            Width           =   1575
         End
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำใบสั่งบริการใหม่"
      Height          =   300
      Left            =   60
      TabIndex        =   20
      Top             =   6600
      Width           =   1935
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   2040
      TabIndex        =   21
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   3180
      TabIndex        =   22
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9360
      TabIndex        =   26
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   4320
      TabIndex        =   23
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   5460
      TabIndex        =   24
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9600
      TabIndex        =   30
      TabStop         =   0   'False
      Top             =   6240
      Width           =   1905
      _ExtentX        =   3360
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "01/10/2546 08:30:00"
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
   Begin EMS.SmartTextBox txtUpdater 
      Height          =   315
      Left            =   6600
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   6240
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "LOGIN_NAME"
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
   Begin EMS.SmartTextBox txtCreateDate 
      Height          =   315
      Left            =   3510
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   6240
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "01/10/2546 08:30:00"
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
   Begin EMS.SmartTextBox txtCreater 
      Height          =   315
      Left            =   570
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   6240
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "LOGIN_NAME"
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
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10500
      TabIndex        =   27
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10500
      TabIndex        =   28
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   195
      Left            =   0
      TabIndex        =   37
      Top             =   6300
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   195
      Left            =   2670
      TabIndex        =   36
      Top             =   6300
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   195
      Left            =   8520
      TabIndex        =   35
      Top             =   6300
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   195
      Left            =   5730
      TabIndex        =   34
      Top             =   6300
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS331"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_DOC_STATUS_CLOSE = "ปิด"
Private Const CONST_DOC_STATUS_OPEN = "ยังไม่ปิด"
Private Const CONST_DOC_STATUS_NULL = ""

Private Const CONST_COL_COUNT = 20
Private Const CONST_ORDER = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_SERVICE_CODE = 2
Private Const CONST_ORG_CODE_SCODE_RENT = 3
Private Const CONST_ORG_CODE_SCODE_OWNER = 4
Private Const CONST_METER_DEFINE = 5
Private Const CONST_METER_ACTUAL_TD = 6
Private Const CONST_DOC_STATUS = 7
Private Const CONST_MODEL_CODE = 8
Private Const CONST_LUBRICATE_CYCLE = 9
Private Const CONST_OBSTACLE = 10

Private Const CONST_ORG_NAME_OWNER = 11
Private Const CONST_ORG_NAME_RENT = 12
Private Const CONST_SERVICE_ORDER_D_ID = 13
Private Const CONST_DOH_ID = 14

Private Const CONST_ORG_ID_OWNER = 15
Private Const CONST_ORG_ID_RENT = 16
Private Const CONST_SERVICE_TABLE_ID = 17
Private Const CONST_SP_ID = 18

Private mServiceCarID() As String

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mOrgID_Owner As String
Private mOrgCodeScode_Owner As String
Private mOrgID_Rent As String
Private mOrgCodeScode_Rent As String
Private mDOH_ID As String
Private mServiceOrderID As String
Private mServiceOrgID As String
Private mBudgetYear As String
Private mLubricateCycle As String
Private mModelCode As String
Private mFrom322 As Boolean
Private mOrderName As String
Private mSpID As String

Private maMachineID() As String
Private maMachineNo() As String
Private maServiceCode() As String
Private maMeterDefine() As String
Private maMeterActual() As String
Private maOrgIDRent() As String
Private maOrgCodeScodeRent() As String
Private maOrgIDOwner() As String
Private maOrgCodeScodeOwner() As String
Private maLubricateCycle() As String
Private maModelCode() As String
Private maSpID() As String

Private mHaveServiceCenter As Boolean
Private mRecordCount As Long
Private mMode As Enum_ScrMode
Private mMode2 As Enum_ScrMode

Private mSpType As String

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS331"
Private mLock As New clsLockUI
Private Const TITLE_NAME = " ใบสั่งการบริการหล่อลื่น"

'/* send to report
Private mDocNO As String
Private mServiceType As String
Private mServiceTypeDesc As String
Private mDOHNOCar As String
'*/

'Service Variable
Private mServiceOption As String
Private mSvType As String

Private Sub cboServiceCar_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboServiceCar_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboServiceSelect_Click()
On Error GoTo ErrHandle

   Dim strFlag As String
   

   Call GetServiceTypeDesc(cboServiceSelect.listindex + 1, strFlag)
   If strFlag = SEVICE_TYPE_CAR_FLAG Then
      lblServiceCar.Visible = True
      cboServiceCar.Visible = True
      If cboServiceCar.ListCount > 0 Then
         If cboServiceCar.listindex = -1 Then
            cboServiceCar.listindex = 0
         End If
      End If
   Else
      lblServiceCar.Visible = False
      cboServiceCar.Visible = False
      cboServiceCar.listindex = -1
   End If

   If mMode = Add Then
      mServiceOption = "1"
      mSvType = strFlag
      If Not GetServiceOrder Then
         Exit Sub
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboServiceSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mMode2 = Add
   Call SetLocalMode2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim strDocNo As String
   Dim strDate As String
   Dim strOrderName As String

   strDocNo = Trim$(txtP608.Text)
   strDate = mskDate.Text
   strOrderName = Trim$(cboOrderName.Text)
   Call SetLocalMode
   txtP608.Text = strDocNo
   mskDate.Text = strDate
   cboOrderName.TextStamp (strOrderName)
'---------------------------------------
   
   If mRecordCount > 0 Then
      Call FillData
      mMode2 = Ready
   Else
      Call ClearMsk_DOH_Code(mskMachineNo)
      mMode2 = Initial
   End If
   Call SetLocalMode2
   Call FillData
   
   Me.Enabled = True
   If cmdSave.Enabled Then
      cmdSave.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelRec_Click")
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
 
   If MsgBox(GetMsg(Delete_Data_Confirm, ""), vbQuestion + vbDefaultButton2 + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
 
   If Not DeleteServiceOrder Then
      GoTo BEFORE_EXIT
   End If
 
   mDocNO = ""
   txtP608.Text = ""
   Call ClearMsk_DOH_Code(mskMachineNo)
 
 
'   mRecordCount = 0
'   mCArray.Clear
'   mCGridEx.Rebind
 
   mMode2 = Initial
   Call SetLocalMode2
   mMode = Initial
   Call SetLocalMode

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

Private Function DeleteServiceOrder() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeleteServiceOrder = False
   
   strServiceName = "E3_DelServiceOrder"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_ORDER_ID", mServiceOrderID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteServiceOrder = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteServiceOrder")
   err.Raise gErrhandler.LastErrNo, "DeleteServiceOrder", gErrhandler.LastErrMsg
End Function

Private Sub cmdDelRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long

   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกลออกจากใบสั่งบริการ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdRec.RowIndex(grdRec.row)
   mCArray.Remove grdRec.RowIndex(grdRec.row)
   mCGridEx.Rebind
   mRecordCount = mCArray.ItemCount
   Call RefreshGridNo
   grdRec.row = lngRow
   
   Call ClearMsk_DOH_Code(mskMachineNo)
   If mCArray.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode
   Call SetLocalMode2
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RefreshGridNo()
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 1 To mCArray.ItemCount
      mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORDER) = CStr(i)
   Next i
   
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshGridNo")
   err.Raise gErrhandler.LastErrNo, "RefreshGridNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEditRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not ValidateAdd_ServiceOrderDetail Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtLubricateCycle.Text) = 0 Then
      If Not UpdatePlanEquipMeter Then
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
            
      'If Not GetPlanEquip Then
      If Not GetServiceOrderEquip(False) Then
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   Call EditServiceOrder
'   mMode2 = Ready
'   Call SetLocalMode2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub EditServiceOrder()
On Error GoTo ErrHandle

   Dim strDetailType As String
   Dim strDetailTypeFlag As String
   Dim pData() As String
   
   ReDim pData(CONST_COL_COUNT - 1) As String
      
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_DOH_NO) = mskMachineNo.Text
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_SERVICE_CODE) = txtServiceCode.Text
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_METER_DEFINE) = txtMeterDefine.Text
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_METER_ACTUAL_TD) = txtMeterActual.Text
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_OBSTACLE) = Trim$(txtObstacle.Text)
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_LUBRICATE_CYCLE) = mLubricateCycle
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_MODEL_CODE) = mModelCode
   
   'mCArray.data(grdRec.RowIndex(grdRec.Row), CONST_DOC_STATUS) = ""
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_CODE_SCODE_OWNER) = mOrgCodeScode_Owner
   'mCArray.data(grdRec.RowIndex(grdRec.Row), CONST_ORG_NAME_OWNER) = ""
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_CODE_SCODE_RENT) = mOrgCodeScode_Rent
   'mCArray.data(grdRec.RowIndex(grdRec.Row), CONST_ORG_NAME_RENT) = ""
   'mCArray.data(grdRec.RowIndex(grdRec.Row), CONST_SERVICE_ORDER_D_ID) = ""
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_DOH_ID) = mDOH_ID
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_ID_OWNER) = mOrgID_Owner
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_ID_RENT) = mOrgID_Rent
   
   grdRec.RefreshRowIndex (grdRec.RowIndex(grdRec.row))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditServiceOrder")
   err.Raise gErrhandler.LastErrNo, "EditServiceOrder", gErrhandler.LastErrMsg
End Sub

Private Sub cmdMachineBrandID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineBrandID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   SelectDOH = False

   Dim strNo As String

   frmEMSS_301.UnLockOrg = True
   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
   
      strNo = Format_Machine(frmEMSS_301.gDOH_NO, False)
      If Len(strNo) = 8 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.Gov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.Gov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      ElseIf Len(strNo) = 9 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.NonGov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.NonGov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      End If
      
      mDOH_ID = frmEMSS_301.gDOH_ID
      mskMachineNo.Text = frmEMSS_301.gDOH_NO

      If Not UpdatePlanEquipMeter Then
         GoTo BEFORE_EXIT
      End If
      'If Not GetPlanEquip Then
      If Not GetServiceOrderEquip(True) Then
         GoTo BEFORE_EXIT
      End If
      
   End If
   Unload frmEMSS_301

   SelectDOH = True

BEFORE_EXIT:
   Unload frmEMSS_301
   Me.Enabled = True
   If mskMachineNo.Enabled Then
      mskMachineNo.SetFocus
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdOKRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateAdd_ServiceOrderDetail Then
      GoTo BEFORE_EXIT
   End If
   
'   If Not GetServiceOrderEqCon Then
'         GoTo BEFORE_EXIT
'   End If
   
   If Len(txtLubricateCycle.Text) = 0 Then
      
      If Not UpdatePlanEquipMeter Then
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      'If Not GetPlanEquip() Then
      If Not GetServiceOrderEquip(False) Then
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
   End If

   Call AddServiceOrder
   mMode2 = Add
   Call SetLocalMode2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOKRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddServiceOrder()
On Error GoTo ErrHandle

   Dim pData() As String

   ReDim pData(CONST_COL_COUNT - 1) As String
 
   pData(CONST_ORDER) = mCArray.ItemCount + 1
   pData(CONST_DOH_NO) = mskMachineNo.Text
   pData(CONST_SERVICE_CODE) = txtServiceCode.Text
   pData(CONST_METER_DEFINE) = Format_Number(txtMeterDefine.Text, 0, True)
   pData(CONST_METER_ACTUAL_TD) = txtMeterActual.Text
   pData(CONST_LUBRICATE_CYCLE) = mLubricateCycle
   pData(CONST_MODEL_CODE) = mModelCode
   pData(CONST_OBSTACLE) = ""
   
   pData(CONST_DOC_STATUS) = ""
   pData(CONST_ORG_CODE_SCODE_OWNER) = mOrgCodeScode_Owner
   pData(CONST_ORG_NAME_OWNER) = ""
   pData(CONST_ORG_CODE_SCODE_RENT) = mOrgCodeScode_Rent
   pData(CONST_ORG_NAME_RENT) = ""
   pData(CONST_SERVICE_ORDER_D_ID) = ""
   pData(CONST_DOH_ID) = mDOH_ID
   pData(CONST_ORG_ID_OWNER) = mOrgID_Owner
   pData(CONST_ORG_ID_RENT) = mOrgID_Rent
   pData(CONST_SP_ID) = mSpID
   
   If Not mCArray.Add(pData) Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridEx.Rebind
   mRecordCount = mCArray.ItemCount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddServiceOrder")
   err.Raise gErrhandler.LastErrNo, "AddServiceOrder", gErrhandler.LastErrMsg
End Sub

Private Sub cmdP608_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDocNo Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP608_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDocNo() As Boolean
On Error GoTo ErrHandle

   frmEMSS331s.show vbModal
   
   If frmEMSS331s.Selected Then
   
      txtP608.Text = frmEMSS331s.DocNo
      mServiceOrderID = frmEMSS331s.ServiceOrderID
      mServiceOrgID = frmEMSS331s.OrgID
      
      mServiceOption = "2"
      If Not GetServiceOrder Then
         mMode2 = Initial
         Call SetLocalMode2
         mMode = Initial
         Call SetLocalMode
         GoTo BEFORE_EXIT
      End If
      
      Call RefreshMode
   
   End If

BEFORE_EXIT:
   Unload frmEMSS331s
   Me.Enabled = True
   If txtP608.Enabled Then
      txtP608.SetFocus
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDocNo")
   err.Raise gErrhandler.LastErrNo, "SelectDocNo", gErrhandler.LastErrMsg
End Function

Private Sub SetCommandOrg()
On Error GoTo ErrHandle

   If mMode = Ready Then
      If mServiceOrgID <> gUser.ORG_ID Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         'cmdPrint.Enabled = False
         'cmdSD123.Enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCommandOrg")
   err.Raise gErrhandler.LastErrNo, "SetCommandOrg", gErrhandler.LastErrMsg
End Sub

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF303
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mDocNO, "DOC_NO")
   Call clsReport.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call clsReport.AddParam(mServiceOption, "SERVICE_OPTION")

   

   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long

   If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)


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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not SelectDocNo Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function GetServiceOrder() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strT As String
   Dim strD As String
   Dim strServiceType As String
   Dim strServiceTypeDesc As String
   Dim strStatus As String
   Dim strDohNoCar As String

   GetServiceOrder = False
   
   strServiceName = "E3_GetServiceOrder"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtP608.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", mSvType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

If mServiceOption <> "1" Then
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "ใบสั่งการบริการหล่อลื่น") Then
      GoTo BEFORE_EXIT
   End If
End If
   
   If mServiceOption <> "1" Then
      '/* send to report
      mDocNO = SASDGetValue(gSASc, lngSout, "DOC_NO")
      mServiceType = SASDGetValue(gSASc, lngSout, "SERVICE_TYPE")
      mServiceTypeDesc = GetServiceTypeDesc2(mServiceType)
      strDohNoCar = SASDGetValue(gSASc, lngSout, "DOH_NO_CAR")
      If Len(strDohNoCar) > 0 Then
         'mDOHNOCar = Format_Machine(strDohNoCar, True)
         If Len(strDohNoCar) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
           strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask8)
         Else
            strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask9)
         End If
         cboServiceCar.listindex = FindItemComboBox(cboServiceCar, strDohNoCar)
         mDOHNOCar = strDohNoCar
      End If
      '*/
      
      mServiceOrgID = SASDGetValue(gSASc, lngSout, "ORG_ID")
      mServiceOrderID = SASDGetValue(gSASc, lngSout, "SERVICE_ORDER_ID")
      txtOrgCode.Text = Format_OrgAddress(SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE_ORDER"), True)
      txtOrgName.Text = SASDGetValue(gSASc, lngSout, "ORG_NAME")
      If mServiceOption <> "1" Then
         mskDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"), True)
      End If
      mBudgetYear = SASDGetValue(gSASc, lngSout, "BUDGED_YEAR")
      strServiceType = SASDGetValue(gSASc, lngSout, "SERVICE_TYPE")
      strServiceTypeDesc = GetServiceTypeDesc2(strServiceType)
      cboServiceSelect.listindex = FindItemComboBox(cboServiceSelect, strServiceTypeDesc)
      cboOrderName.Text = SASDGetValue(gSASc, lngSout, "ORDER_NAME")
      
      txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
      txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
      txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
      txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
      mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
      ReDim pData(CONST_COL_COUNT - 1) As String
   
      For i = 1 To mRecordCount
   
         lngRow = i - 1
   
         pData(CONST_ORDER) = CStr(i)
         pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
         pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow), True)
         pData(CONST_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
         pData(CONST_METER_DEFINE) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow), 0, True)
         
         strStatus = SASDGetValue_Array(gSASc, lngSout, "DOC_STATUS", lngRow)
         If strStatus = gReqStatus.Open Then
            pData(CONST_DOC_STATUS) = CONST_DOC_STATUS_OPEN
         ElseIf strStatus = gReqStatus.Close Then
            pData(CONST_DOC_STATUS) = CONST_DOC_STATUS_CLOSE
         Else
            pData(CONST_DOC_STATUS) = CONST_DOC_STATUS_NULL
         End If
         
         pData(CONST_OBSTACLE) = SASDGetValue_Array(gSASc, lngSout, "OBSTACLE", lngRow)
         pData(CONST_ORG_ID_OWNER) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_OWNER", lngRow)
         pData(CONST_ORG_CODE_SCODE_OWNER) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow))
         pData(CONST_ORG_NAME_OWNER) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME_OWNER", lngRow)
         pData(CONST_ORG_ID_RENT) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_RENT", lngRow)
         pData(CONST_ORG_CODE_SCODE_RENT) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_RENT", lngRow))
         pData(CONST_ORG_NAME_RENT) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME_RENT", lngRow)
         pData(CONST_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "MODEL_CODE", lngRow)
         pData(CONST_LUBRICATE_CYCLE) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow), 0, True)
   
         pData(CONST_SERVICE_ORDER_D_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_ORDER_D_ID", lngRow)
         pData(CONST_SERVICE_TABLE_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_ID", lngRow)
         pData(CONST_SP_ID) = SASDGetValue_Array(gSASc, lngSout, "SP_ID", lngRow)
   
         strT = Format_Number(SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_T", lngRow), 0, True)
         strD = Format_Number(SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_D", lngRow), 0, True)
         If strT <> strD And Len(strD) > 0 Then
            pData(CONST_METER_ACTUAL_TD) = "(" & strD & ") " & strT
         Else
            pData(CONST_METER_ACTUAL_TD) = strT
         End If
   
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
   
      Next i
      
      mCGridEx.Rebind
   Else
      cboOrderName.Text = SASDGetValue(gSASc, lngSout, "ORDER_NAME")
   End If
   
   GetServiceOrder = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceOrder")
   err.Raise gErrhandler.LastErrNo, "GetServiceOrder", gErrhandler.LastErrMsg
End Function

Public Function GetServiceOrderEqCon() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strTmp As String
   Dim RowCount As Integer

   GetServiceOrderEqCon = False
   
   strServiceName = "E3_GetServiceOrderEqCon"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To mCArray.ItemCount - 1
         If Not SASDAddVar_Array(gSASc, lngSin, "DOH_NO", Format_Machine(mskMachineNo, False), i) Then
            GoTo BEFORE_EXIT
         End If
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "RECORD_COUNT", Trim$(CStr(mCArray.ItemCount))) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   strTmp = SASDGetValue(gSASc, lngSout, "FLAG_OUT")
   
   If strTmp = "Y" Then
      strTmp = SASDGetValue(gSASc, lngSout, "DOH_NO")
      If MsgBox("หมายเลขเครื่องจักรกล " & strTmp & " นี้อยู่ในประกันบริการหล่อลื่น ต้องการสั่งบริการหล่อลื่นหรือไม่", vbQuestion + vbDefaultButton2 + vbYesNo, "ยืนยัน") = vbNo Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   GetServiceOrderEqCon = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceOrderEqCon")
   err.Raise gErrhandler.LastErrNo, "GetServiceOrderEqCon", gErrhandler.LastErrMsg
End Function

Private Function GetServiceOrderEquip(pDefault As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long
   Dim lngCount As Long
   Dim lngCountGet As Long
   Dim lngRow As Long
   Dim strServiceCode As String

   GetServiceOrderEquip = False
   
   mSpID = ""
   
   strServiceName = "E3_GetServiceOrderEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

  
   If Not SASDAddVar_Array(gSASc, lngSin, "DOH_NO", Format_Machine(mskMachineNo.Text, False), 0) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", "1") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "หมายเลขเครื่องจักรกล") Then
      GoTo BEFORE_EXIT
   End If

   lngCountGet = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))

   For i = 1 To lngCountGet
      lngRow = i - 1
      mDOH_ID = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      
      strServiceCode = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      If Len(strServiceCode) = 0 Then
         MsgBox "ไม่พบข้อมูล EC1", vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
      End If
      mSpID = Left$(strServiceCode, 1)
      If pDefault Then
         txtServiceCode.Text = strServiceCode
         txtMeterDefine.Text = Format_Number(SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow), 0, True)
      End If
      
      mOrgID_Rent = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_RENT", lngRow)
      mOrgCodeScode_Rent = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_RENT", lngRow)
      mOrgID_Owner = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_OWNER", lngRow)
      mOrgCodeScode_Owner = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow)
      
      mLubricateCycle = Format_Number(SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow), 0, True)
      mModelCode = SASDGetValue_Array(gSASc, lngSout, "MODEL_CODE", lngRow)
      txtModeCode.Text = mModelCode
      txtLubricateCycle.Text = Format_Number(mLubricateCycle, 0, True)
      mSpID = SASDGetValue_Array(gSASc, lngSout, "SP_ID", lngRow)
      lblSpDesc.Caption = GetSP_DESC_SH(CLng(mSpID))
      
   Next i

   GetServiceOrderEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceOrderEquip")
   err.Raise gErrhandler.LastErrNo, "GetServiceOrderEquip", gErrhandler.LastErrMsg
End Function

Private Sub cmdSD123_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectServiceTable

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSD123_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectServiceTable()
On Error GoTo ErrHandle

   If mServiceOrgID <> gUser.ORG_ID Then
      frmEMSS332.DisabledAllCommand = True
   End If
   frmEMSS332.GetDataOnload = True
   frmEMSS332.From331 = True
   frmEMSS332.ServiceTableID = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_SERVICE_TABLE_ID)
   frmEMSS332.ServiceOrderDetailID = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_SERVICE_ORDER_D_ID)
   frmEMSS332.DocNo = Trim$(txtP608.Text)
   frmEMSS332.DohNo = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_DOH_NO)
   
   Call Openform_Child(frmEMSS332, , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectServiceTable")
   err.Raise gErrhandler.LastErrNo, "SelectServiceTable", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearMsk_DOH_Code(mskMachineNo)
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME
   
   If cboServiceSelect.ListCount > 0 Then
      cboServiceSelect.listindex = 0
   End If

   
   txtP608.Text = ""
   mskDate.Text = gConstMskDate
   If cboServiceCar.ListCount > 0 Then
      cboServiceCar.listindex = 0
   End If

   mServiceOption = "1"
   mSvType = "A"
   If Not GetServiceOrder Then
      Exit Sub
   End If
   mServiceOption = ""
   
   mMode = Add
   mMode2 = Initial
   Call SetLocalMode
   Call SetLocalMode2
      
   Me.Enabled = True
   txtP608.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function InsertServiceOrder() As Boolean
On Error GoTo ErrHandle

   InsertServiceOrder = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim strDOH_ID As String
   Dim strMeterDefine As String
   Dim strLubricateCycle As String
   Dim strServiceCode As String
   Dim strOrgIDRent As String
   Dim strOrgIDOwner As String
   Dim lngCode As Long
   Dim lngRowCount As Long
   Dim strFlag As String
   Dim strDohIdCar As String
   Dim strModelCode As String

   InsertServiceOrder = False
   
   strServiceName = "E3_InsServiceOrder"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtP608.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORDER_NAME", Trim$(cboOrderName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   Call GetServiceTypeDesc(cboServiceSelect.listindex + 1, strFlag)
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", strFlag) Then
      GoTo BEFORE_EXIT
   End If
   If strFlag = SEVICE_TYPE_CAR_FLAG Then
      strDohIdCar = mServiceCarID(cboServiceCar.listindex + 1)
   Else
      strDohIdCar = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID_CAR", strDohIdCar) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
   
      strDOH_ID = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_DOH_ID))
      strMeterDefine = Format_Number(Trim$(mCArray.data(grdRec.RowIndex(i), CONST_METER_DEFINE)), 0, False)
      strLubricateCycle = Format_Number(Trim$(mCArray.data(grdRec.RowIndex(i), CONST_LUBRICATE_CYCLE)), 0, False)
      strServiceCode = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_SERVICE_CODE))
      strOrgIDRent = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_ORG_ID_RENT))
      strOrgIDOwner = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_ORG_ID_OWNER))
      strModelCode = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_MODEL_CODE))
            
      If Not SASDAddVar_Array(gSASc, lngSin, "DOH_ID", strDOH_ID, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "METER_DEFINE", strMeterDefine, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "LUBRICATE_CYCLE", strLubricateCycle, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "SERVICE_CODE", strServiceCode, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "ORG_ID_RENT", strOrgIDRent, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "ORG_ID_OWNER", strOrgIDOwner, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "MODEL_CODE", strModelCode, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      
      lngRowCount = lngRowCount + 1
      
   Next i
   
   If lngRowCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout, lngCode) Then
      If lngCode = RET_DUPLICATE_DATA Then
         Me.Enabled = True
         txtP608.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertServiceOrder = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertServiceOrder")
   err.Raise gErrhandler.LastErrNo, "InsertServiceOrder", gErrhandler.LastErrMsg
End Function

Private Function UpdateServiceOrder() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOrderID As String
   Dim i As Long
   Dim lngRowCount As Long
   Dim strFlag As String
   Dim strDOH_ID As String
   Dim strMeterDefine As String
   Dim strLubricateCycle As String
   Dim strServiceCode As String
   Dim strOrgIDRent As String
   Dim strOrgIDOwner As String
   Dim strDohIdCar As String
   Dim strModelCode As String

   UpdateServiceOrder = False

   strServiceName = "E3_UpdServiceOrder"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_ORDER_ID", mServiceOrderID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtP608.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORDER_NAME", Trim$(cboOrderName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   Call GetServiceTypeDesc(cboServiceSelect.listindex + 1, strFlag)
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", strFlag) Then
      GoTo BEFORE_EXIT
   End If
   If strFlag = SEVICE_TYPE_CAR_FLAG Then
      strDohIdCar = mServiceCarID(cboServiceCar.listindex + 1)
   Else
      strDohIdCar = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID_CAR", strDohIdCar) Then
      GoTo BEFORE_EXIT
   End If
    
   For i = 1 To mCArray.ItemCount
   
      If Len(mCArray.data(grdRec.RowIndex(i), CONST_SERVICE_TABLE_ID)) = 0 Then
         
         lngRowCount = lngRowCount + 1
   
         strDOH_ID = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_DOH_ID))
         strMeterDefine = Format_Number(Trim$(mCArray.data(grdRec.RowIndex(i), CONST_METER_DEFINE)), 0, False)
         strLubricateCycle = Format_Number(Trim$(mCArray.data(grdRec.RowIndex(i), CONST_LUBRICATE_CYCLE)), 0, False)
         strServiceCode = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_SERVICE_CODE))
         strOrgIDRent = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_ORG_ID_RENT))
         strOrgIDOwner = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_ORG_ID_OWNER))
         strModelCode = Trim$(mCArray.data(grdRec.RowIndex(i), CONST_MODEL_CODE))
            
         If Not SASDAddVar_Array(gSASc, lngSin, "DOH_ID", strDOH_ID, lngRowCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "METER_DEFINE", strMeterDefine, lngRowCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "LUBRICATE_CYCLE", strLubricateCycle, lngRowCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "SERVICE_CODE", strServiceCode, lngRowCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "ORG_ID_RENT", strOrgIDRent, lngRowCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "ORG_ID_OWNER", strOrgIDOwner, lngRowCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "MODEL_CODE", strModelCode, lngRowCount - 1) Then
            GoTo BEFORE_EXIT
         End If
      
      End If
      
   Next i
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateServiceOrder = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateServiceOrder")
   err.Raise gErrhandler.LastErrNo, "UpdateServiceOrder", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If mMode = Add Then
      mDocNO = ""
      txtP608.Text = ""
      Call ClearMsk_DOH_Code(mskMachineNo)
      mMode = Initial
      mMode2 = Initial
'      mRecordCount = 0
'      mCArray.Clear
'      mCGridEx.Rebind
   Else
      txtP608.Text = mDocNO
      mServiceOption = "2"
      If Not GetServiceOrder Then
         mMode2 = Initial
         Call SetLocalMode2
         mMode = Initial
         Call SetLocalMode
         GoTo BEFORE_EXIT
      End If
      mMode = Ready
      If mRecordCount > 0 Then
         mMode2 = Ready
      Else
         mMode2 = Initial
      End If
        
   End If
   
   Call SetLocalMode2
   Call SetLocalMode
   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

   mMode = Edit
'   mMode2 = Ready
   Call SetLocalMode
   Call SetLocalMode2
   Call FillData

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

   If mFrom322 Then
      frmEMSS322.ShowDataNotFound = False
      frmEMSS322.NotShowOverService = True
      Call frmEMSS322.SearchLubricateSchedule
      Call frmEMSS322.RefreshMode
      mFrom322 = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload Me
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetServiceOrderEqCon Then
      GoTo BEFORE_EXIT
   End If
   
   If mMode = Add Then
      If Not InsertServiceOrder Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mMode = Edit Then
      If Not UpdateServiceOrder Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   mServiceOption = "2"
   If Not GetServiceOrder Then
      mMode2 = Initial
      Call SetLocalMode2
      mMode = Initial
      Call SetLocalMode
      GoTo BEFORE_EXIT
   End If

'   If mRecordCount > 0 Then
'      mMode2 = Ready
'   Else
'      mMode2 = Initial
'   End If
'   Call SetLocalMode2
'   mMode = Ready
'   Call SetLocalMode
'   Call FillData
   Call RefreshMode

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

Public Sub RefreshMode()
On Error GoTo ErrHandle
   
   If mRecordCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2
   mMode = Ready
   Call SetLocalMode
   Call FillData
   Call SetCommandOrg
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshMode")
   err.Raise gErrhandler.LastErrNo, "RefreshMode", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Dim i As Long
   Dim pData() As String

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdP608.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSD123.tag = "DETAIL"
   
   mSpType = SP_DESC_SH1 & "/" & SP_DESC_SH2 & "/" & SP_DESC_SH3
   Call InitForm_Style(Me)
   Call InitGrid
   Call SETUI
   
   cboOrderName.Clone = gCboOfficer
   cboOrderName.LockLevel = cbsOffice
   
   If mFrom322 Then
      cboOrderName.TextStamp (mOrderName)
   End If
   
   If mRecordCount > 0 Then

      For i = 1 To mRecordCount
      
         ReDim pData(CONST_COL_COUNT - 1) As String
         
         pData(CONST_ORDER) = CStr(i)
         pData(CONST_DOH_NO) = maMachineNo(i)
         pData(CONST_SERVICE_CODE) = maServiceCode(i)
         pData(CONST_METER_DEFINE) = maMeterDefine(i)
         pData(CONST_METER_ACTUAL_TD) = ""
         pData(CONST_OBSTACLE) = ""
         pData(CONST_DOC_STATUS) = ""
         pData(CONST_ORG_CODE_SCODE_OWNER) = maOrgCodeScodeOwner(i)
         pData(CONST_ORG_NAME_OWNER) = ""
         pData(CONST_ORG_CODE_SCODE_RENT) = maOrgCodeScodeRent(i)
         pData(CONST_ORG_NAME_RENT) = ""
         pData(CONST_LUBRICATE_CYCLE) = maLubricateCycle(i)
         pData(CONST_MODEL_CODE) = maModelCode(i)
         pData(CONST_SERVICE_ORDER_D_ID) = ""
         pData(CONST_DOH_ID) = maMachineID(i)
         pData(CONST_ORG_ID_OWNER) = maOrgIDOwner(i)
         pData(CONST_ORG_ID_RENT) = maOrgIDRent(i)
         pData(CONST_SP_ID) = maSpID(i)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
                 
      Next i
      
      mCGridEx.Rebind
      mMode2 = Ready
   
   Else
      mMode2 = Initial
   End If
   
   Call SetLocalMode2
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSelect As Long
   Dim strSelect As String
   
   Call InitMaskMachine(mskMachineNo)
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME
   
   cboServiceSelect.Clear
   For i = 1 To SEVICE_TYPE_COUNT
      cboServiceSelect.AddItem GetServiceTypeDesc(i)
   Next i
   
   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
   End If
   
   If mMode = Add Then
      lngSelect = frmEMSS322.ServiceSelect
      If lngSelect < cboServiceSelect.ListCount Then
         cboServiceSelect.listindex = lngSelect
      End If
      
      strSelect = frmEMSS322.ServiceCar
      cboServiceCar.listindex = FindItemComboBox(cboServiceCar, strSelect)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdRec, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้เช่า", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ครบกำหนด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ที่บริการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะปิดงาน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรูปแบบบริการหล่อลื่น", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รอบบริการหล่อลื่น", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชี้แจงอุปสรรคโดยย่อ", 5, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME_OWNER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CORG_NAME_RENT", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_ORDER_D_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID_OWNER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_SERVICE_TABLE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SP_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 24
   
   Call CrateGrid(grdRec, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdRec, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   grdRec.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ListLubricateCar() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRecorCount As Long
   Dim strServiceType As String
   Dim strDohNo As String
   Dim strDohId As String
   Dim lngDohAmount As Long

   ListLubricateCar = False
   
   strServiceName = "E3_LstLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "2") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecorCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim mServiceCarID(lngRecorCount) As String

   cboServiceCar.Clear
   For i = 1 To lngRecorCount
   
      lngRow = i - 1
      
      strDohId = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      strDohNo = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
      If Len(strDohNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         strDohNo = FormatMask(strDohNo, gConstMachineMask8)
      Else
         strDohNo = FormatMask(strDohNo, gConstMachineMask9)
      End If
      strServiceType = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TYPE", lngRow)
      If strServiceType = SEVICE_TYPE_CENTER_FLAG Then
         mHaveServiceCenter = True
      ElseIf strServiceType = SEVICE_TYPE_CAR_FLAG Then
         lngDohAmount = lngDohAmount + 1
         mServiceCarID(lngDohAmount) = strDohId
         cboServiceCar.AddItem strDohNo
      End If
      
   Next i
   
   If cboServiceCar.ListCount > 0 Then
      cboServiceCar.listindex = 0
   End If
   
   ListLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListLubricateCar")
   err.Raise gErrhandler.LastErrNo, "ListLubricateCar", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)
   Me.Enabled = True
   If mskDate.Enabled Then
      mskDate.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS331 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Dim blnFraEdit_Enabled As Boolean
      
   Call SetMode(Me, mMode)
   If mMode = Add Then
      
      blnFraEdit_Enabled = True
      txtP608.Locked = False
      cmdP608.Enabled = False
      cboOrderName.Enabled = True
      
      cboServiceSelect.Enabled = True
      mskMachineNo.Enabled = True
      
      cboServiceCar.Enabled = True
      cmdSD123.Enabled = cBoolTag(cmdSD123.tag)
      cmdSD123.Visible = False
      
      mskDate.Enabled = True
      cmdDate.Enabled = True
         
'      If cboServiceSelect.ListCount > 0 Then
'         cboServiceSelect.listindex = 0
'      End If
'      txtP608.Text = ""
'      mskDate.Text = gConstMskDate
'      If cboServiceCar.ListCount > 0 Then
'         cboServiceCar.listindex = 0
'      End If
'      cboOrderName.Text = ""

      txtCreateDate.Text = ""
      txtCreater.Text = ""
      txtUpdateDate.Text = ""
      txtUpdater.Text = ""
      
   ElseIf mMode = Edit Then
   
      blnFraEdit_Enabled = True
      txtP608.Locked = False
      cmdP608.Enabled = False
      cboOrderName.Enabled = True
      
      cboServiceSelect.Enabled = True
      mskMachineNo.Enabled = True
      mskDate.Enabled = True
      cboServiceCar.Enabled = True
      cmdSD123.Enabled = cBoolTag(cmdSD123.tag)
      cmdSD123.Visible = False
      cmdDate.Enabled = True
      
   ElseIf mMode = Initial Then
   
      mCArray.Clear
      mCGridEx.Rebind
   
      blnFraEdit_Enabled = False
      txtP608.Locked = False
      cmdP608.Enabled = cBoolTag(cmdP608.tag)
      cboOrderName.Enabled = False
      
      cboServiceSelect.Enabled = False
      mskMachineNo.Enabled = False
      mskDate.Enabled = False
      cboServiceCar.Enabled = False
      cmdSD123.Enabled = cBoolTag(cmdSD123.tag)
      cmdSD123.Visible = False
      cmdDate.Enabled = False
      
      cboServiceSelect.listindex = -1
      mskDate.Text = gConstMskDate
      cboServiceCar.listindex = -1
      cboOrderName.Text = ""
      
      txtCreateDate.Text = ""
      txtCreater.Text = ""
      txtUpdateDate.Text = ""
      txtUpdater.Text = ""
      
   ElseIf mMode = Ready Then
   
      blnFraEdit_Enabled = False
      txtP608.Locked = False
      cmdP608.Enabled = cBoolTag(cmdP608.tag)
      cboOrderName.Enabled = False
      
      cboServiceSelect.Enabled = False
      mskMachineNo.Enabled = False
      mskDate.Enabled = False
      cboServiceCar.Enabled = False
      cmdSD123.Enabled = cBoolTag(cmdSD123.tag)
      cmdSD123.Visible = True
      cmdDate.Enabled = False
      
   End If
   
   cboOrderName.TabStop = Not txtCreateDate.Locked
   
   Me.Enabled = True
   cmdAddRec.Enabled = blnFraEdit_Enabled And cmdAddRec.Enabled
   cmdEditRec.Enabled = blnFraEdit_Enabled And cmdEditRec.Enabled
   cmdDelRec.Enabled = blnFraEdit_Enabled And cmdDelRec.Enabled
   cmdOKRec.Enabled = blnFraEdit_Enabled And cmdOKRec.Enabled
   cmdCancelRec.Enabled = blnFraEdit_Enabled And cmdCancelRec.Enabled
   cmdMachineBrandID.Enabled = blnFraEdit_Enabled And cmdMachineBrandID.Enabled
   fraEdit.Enabled = blnFraEdit_Enabled
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode2()
On Error GoTo ErrHandle

   Dim blnHeadEnabled As Boolean

   If mMode2 = Add Then
      
      blnHeadEnabled = False
      
      grdRec.Enabled = False
      mskMachineNo.Enabled = True
      cmdMachineBrandID.Enabled = True
      txtServiceCode.Locked = False
      txtMeterDefine.Locked = False
      
      cmdAddRec.Enabled = False
      cmdAddRec.Visible = False
      cmdEditRec.Enabled = True
      cmdEditRec.Visible = False
      cmdDelRec.Enabled = True
      cmdDelRec.Visible = False
      cmdOKRec.Enabled = True
      cmdOKRec.Visible = True
      cmdCancelRec.Enabled = True
      cmdCancelRec.Visible = True
      
      Call ClearMsk_DOH_Code(mskMachineNo)
      Call ClearTextEdit
      
      Me.Enabled = True
      mskMachineNo.SetFocus
      
      lblSpDesc.Caption = mSpType
      
   ElseIf mMode2 = Edit Then
   
   ElseIf mMode2 = Initial Then
   
      blnHeadEnabled = True
   
      grdRec.Enabled = True
      mskMachineNo.Enabled = False
      cmdMachineBrandID.Enabled = False
      txtServiceCode.Locked = True
      txtMeterDefine.Locked = True
   
      cmdAddRec.Enabled = True
      cmdAddRec.Visible = True
      cmdEditRec.Enabled = True
      cmdEditRec.Visible = False
      cmdDelRec.Enabled = True
      cmdDelRec.Visible = False
      cmdOKRec.Enabled = True
      cmdOKRec.Visible = False
      cmdCancelRec.Enabled = True
      cmdCancelRec.Visible = False
      
      mRecordCount = 0
      mCArray.Clear
      mCGridEx.Rebind
      
      ClearTextEdit
      
      lblSpDesc.Caption = mSpType
      
   ElseIf mMode2 = Ready Then
   
      blnHeadEnabled = True
   
      grdRec.Enabled = True
      mskMachineNo.Enabled = True
      cmdMachineBrandID.Enabled = True
      txtServiceCode.Locked = False
      txtMeterDefine.Locked = False
   
      cmdAddRec.Enabled = True
      cmdAddRec.Visible = True
      cmdEditRec.Enabled = True
      cmdEditRec.Visible = True
      cmdDelRec.Enabled = True
      cmdDelRec.Visible = True
      cmdOKRec.Enabled = True
      cmdOKRec.Visible = False
      cmdCancelRec.Enabled = True
      cmdCancelRec.Visible = False
   
   End If
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode2")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode2", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextEdit()
On Error GoTo ErrHandle

   txtServiceCode.Text = ""
   txtMeterDefine.Text = ""
   txtMeterActual.Text = ""
   txtObstacle.Text = ""
   
   txtModeCode.Text = ""
   txtLubricateCycle.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextEdit")
   err.Raise gErrhandler.LastErrNo, "ClearTextEdit", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   Dim strServiceTableID As String

   If grdRec.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
'   If mServiceOption <> "1" Then
      mskMachineNo.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_DOH_NO)
'   End If
   txtServiceCode.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_SERVICE_CODE)
   txtMeterDefine.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_METER_DEFINE)
   txtMeterActual.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_METER_ACTUAL_TD)
   txtObstacle.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_OBSTACLE)
   strServiceTableID = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_SERVICE_TABLE_ID)
   txtLubricateCycle.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_LUBRICATE_CYCLE)
   txtModeCode.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_MODEL_CODE)
   
   mLubricateCycle = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_LUBRICATE_CYCLE)
   mModelCode = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_MODEL_CODE)
   mOrgCodeScode_Owner = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_CODE_SCODE_OWNER)
   mOrgCodeScode_Rent = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_CODE_SCODE_RENT)
   mDOH_ID = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_DOH_ID)
   mOrgID_Owner = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_ID_OWNER)
   mOrgID_Rent = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_ORG_ID_RENT)
   lblSpDesc.Caption = GetSP_DESC_SH(mCArray(grdRec.row, CONST_SP_ID))
   
   If Len(strServiceTableID) > 0 Then
      cmdDelRec.Enabled = False
      cmdEditRec.Enabled = False
      If mMode = Ready Then
         cmdSD123.Enabled = cBoolTag(cmdSD123.tag)
      End If
   Else
      If mMode = Edit Or mMode = Add Then
         cmdDelRec.Enabled = True
         cmdEditRec.Enabled = True
      End If
      cmdSD123.Enabled = False

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub grdRec_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

'   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdRec_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdRec_SelectionChange()
On Error GoTo ErrHandle
   
   Call FillData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdRec_SelectionChange")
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

Private Sub mskMachineNo_Change()
On Error GoTo ErrHandle
   
   txtServiceCode.Text = ""
   txtMeterDefine.Text = ""
   
   txtMeterActual.Text = ""
   txtObstacle.Text = ""
   
   txtModeCode.Text = ""
   txtLubricateCycle.Text = ""
   
   mLubricateCycle = ""
   mModelCode = ""
   mOrgCodeScode_Owner = ""
   mOrgCodeScode_Rent = ""
   mDOH_ID = ""
   mOrgID_Owner = ""
   mOrgID_Rent = ""
   lblSpDesc.Caption = mSpType
   mSpID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(mskMachineNo, True, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineNo.Enabled Then
         mskMachineNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdatePlanEquipMeter Then
      Me.Enabled = True
      If mskMachineNo.Enabled Then
         mskMachineNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'If Not GetPlanEquip Then
   If Not GetServiceOrderEquip(True) Then
      Me.Enabled = True
      If mskMachineNo.Enabled Then
         mskMachineNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   If mskMachineNo.Enabled Then
      Call SetHighLightMaskEdBox(mskMachineNo)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdatePlanEquipMeter() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strNo As String

   UpdatePlanEquipMeter = False
   
   strServiceName = "E3_UpdPlanEquipMeter"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strNo = Format_Machine(mskMachineNo, False)
      
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strNo) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePlanEquipMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePlanEquipMeter")
   err.Raise gErrhandler.LastErrNo, "UpdatePlanEquipMeter", gErrhandler.LastErrMsg
End Function

Private Function GetPlanEquip() As Boolean
'On Error GoTo ErrHandle

'   Dim i As Long
'   Dim lngSin As Long
'   Dim lngSout As Long
'   Dim strServiceName As String
'   Dim strStatus As String
'   Dim lngModelType As Long
'
'   GetPlanEquip = False
'
'   strServiceName = "E3_GetPlanEquip"
'
'   lngSin = gSASc.SASDAlloc
'
'   If Not SASDClear(gSASc, lngSin) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(Trim$(mskMachineNo.Text), False)) Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, lngSin, "SP_ID", "") Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, lngSin, "OWNER_ORG_ID", gUser.ORG_ID) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   txtMeterDefine.Text = gSASc.SASDGetValue(lngSout, "METER_DEFINE")
'   txtServiceCode.Text = gSASc.SASDGetValue(lngSout, "SERVICE_CODE")
'   mOrgID_Rent = gSASc.SASDGetValue(lngSout, "ORG_ID_RENT")
'   mOrgCodeScode_Rent = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_RENT"))
'   mOrgID_Owner = gSASc.SASDGetValue(lngSout, "ORG_ID_OWNER")
'   mOrgCodeScode_Owner = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_OWNER"))
'   mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")
'   mLubricateCycle = gSASc.SASDGetValue(lngSout, "LUBRICATE_CYCLE")
'
'   GetPlanEquip = True

'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, lngSin, lngSout)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, lngSin, lngSout)
'   Call gErrhandler.LogError(MODULE_NAME, "GetPlanEquip")
'   err.Raise gErrhandler.LastErrNo, "GetPlanEquip", gErrhandler.LastErrMsg
End Function

Private Sub txtMeterDefine_LostFocus()
On Error GoTo ErrHandle

   If GetLenght(txtMeterDefine.Text) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtMeterDefine.Text = txtMeterDefine.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeterDefine_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP608_Change()
On Error GoTo ErrHandle

   If mMode = Ready Then
      
'      mRecordCount = 0
'      mCArray.Clear
'      mCGridEx.Rebind
      Call ClearMsk_DOH_Code(mskMachineNo)
      
      mMode2 = Initial
      mMode = Initial
      
      Call SetLocalMode2
      Call SetLocalMode
   
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP608_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP608)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   ValidateData = False
   
   If Not ValidateServiceOrder Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateServiceOrderDetail Then
      GoTo BEFORE_EXIT
   End If
   
   'Validate Officer
   Call cls.AddCombo(cboOrderName)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateServiceOrder() As Boolean
On Error GoTo ErrHandle

   Dim strFlag As String
   
   ValidateServiceOrder = False
   
   If Len(Trim$(txtP608.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtP608.Enabled Then
         txtP608.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboServiceSelect.listindex < 0 Then
      MsgBox GetMsg(Require_Data_Combo, "หน่วยบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboServiceSelect.Enabled Then
         cboServiceSelect.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call GetServiceTypeDesc(cboServiceSelect.listindex + 1, strFlag)
   If strFlag = SEVICE_TYPE_CENTER_FLAG Then
      If Not mHaveServiceCenter Then
         If strFlag = SEVICE_TYPE_CENTER_FLAG Then
            MsgBox GetMsg(Invalid_Data, "หน่วยบริการ") & " (ตรวจสอบหน่วยบริการหล่อลื่น ประจำหน่วยงาน)", vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboServiceSelect.Enabled Then
               cboServiceSelect.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not Validate_Date(mskDate.Text, True, , "วันที่") Then
      Me.Enabled = True
      If mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If strFlag = SEVICE_TYPE_CAR_FLAG Then
      If cboServiceCar.listindex < 0 Then
      
         If Len(cboServiceCar.Text) = 0 Then
            MsgBox GetMsg(Require_Data_Combo, "หมายเลขรถบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboServiceCar.Enabled Then
               cboServiceCar.SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            MsgBox GetMsg(Invalid_Data, "หมายเลขรถบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboServiceCar.Enabled Then
               cboServiceCar.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      End If
   End If
   
   If Len(Trim$(cboOrderName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ผู้สั่งบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboOrderName.Enabled Then
         cboOrderName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateServiceOrder = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateServiceOrder")
   err.Raise gErrhandler.LastErrNo, "ValidateServiceOrder", gErrhandler.LastErrMsg
End Function

Private Function ValidateServiceOrderDetail() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngCount As Long
   Dim strNo As String

   ValidateServiceOrderDetail = False
   
   lngCount = mCArray.ItemCount
   If lngCount = 0 Then
      MsgBox GetMsg(Missing_Data, "ในตารางอย่างน้อย 1 รายการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cmdMachineBrandID.Enabled Then
         cmdMachineBrandID.SetFocus
      ElseIf cmdAddRec.Enabled Then
         cmdAddRec.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To lngCount
      strNo = mCArray.data(grdRec.RowIndex(i), CONST_DOH_NO)
      For j = 1 To lngCount
         If strNo = mCArray.data(grdRec.RowIndex(j), CONST_DOH_NO) And i <> j Then
            MsgBox GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      Next j
   Next i
   
   ValidateServiceOrderDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateServiceOrderDetail")
   err.Raise gErrhandler.LastErrNo, "ValidateServiceOrderDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateAdd_ServiceOrderDetail() As Boolean
On Error GoTo ErrHandle

   Dim strNo As String
   Dim i As Long
   Dim lngType As Long

   ValidateAdd_ServiceOrderDetail = False
   
   strNo = mskMachineNo.Text
   
   'If mMode2 <> Add Then
   '   If strNo = mCArray.data(grdRec.RowIndex(grdRec.Row), CONST_DOH_NO) Then
   '      ValidateAdd_ServiceOrderDetail = True
   '      GoTo BEFORE_EXIT
   '   End If
   'End If

   
   If Not Validate_MskMachine(mskMachineNo, True, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineNo.Enabled Then
         mskMachineNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mMode2 = Add Then
      For i = 1 To mCArray.ItemCount
         If strNo = mCArray.data(grdRec.RowIndex(i), CONST_DOH_NO) Then
            MsgBox GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskMachineNo.Enabled Then
               mskMachineNo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 1 To mCArray.ItemCount
         If strNo = mCArray.data(grdRec.RowIndex(i), CONST_DOH_NO) And grdRec.RowIndex(i) <> grdRec.RowIndex(grdRec.row) Then
            MsgBox GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskMachineNo.Enabled Then
               mskMachineNo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   End If
   
   If Len(txtServiceCode.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtServiceCode.Enabled Then
         txtServiceCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(txtServiceCode.Text) <> 2 Then
      MsgBox GetMsg(Invalid_Data, "รหัสบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtServiceCode.Enabled Then
         txtServiceCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   lngType = val(Left$(txtServiceCode.Text, 1))
   If (lngType > 3) Or (lngType < 1) Then
      MsgBox GetMsg(Invalid_Data, "รหัสบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtServiceCode.Enabled Then
         txtServiceCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf mSpID <> CStr(lngType) And Len(mSpID) > 0 Then
      MsgBox GetMsg(Invalid_Data, "รหัสบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtServiceCode.Enabled Then
         txtServiceCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf val(txtServiceCode.Text) = 10 Or val(txtServiceCode.Text) = 20 Or val(txtServiceCode.Text) = 30 Then
      MsgBox GetMsg(Invalid_Data, "รหัสบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtServiceCode.Enabled Then
         txtServiceCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtMeterDefine.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "มิเตอร์ครบกำหนด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMeterDefine.Enabled Then
         txtMeterDefine.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf val(txtMeterDefine.Text) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "มิเตอร์ครบกำหนด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMeterDefine.Enabled Then
         txtMeterDefine.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf GetLenght(txtMeterDefine.Text) > 0 And GetLenght(txtLubricateCycle.Text) > 0 Then
      If CDbl(txtMeterDefine.Text) Mod CDbl(txtLubricateCycle.Text) <> 0 Then
         If MsgBox(GetMsg(Invalid_Data, "มิเตอร์ครบกำหนด", " มิเตอร์ครบกำหนดบริการไม่ตรงกับรอบบริการหล่อลื่น"), vbOKCancel + vbExclamation, MSG_TITLE_EXCLAMATION) = vbCancel Then
            Me.Enabled = True
            If txtMeterDefine.Enabled Then
               txtMeterDefine.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   ValidateAdd_ServiceOrderDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAdd_ServiceOrderDetail")
   err.Raise gErrhandler.LastErrNo, "ValidateAdd_ServiceOrderDetail", gErrhandler.LastErrMsg
End Function

Private Sub txtP608_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not (mMode = Initial Or mMode = Ready) Then
      GoTo BEFORE_EXIT
   End If
   
   txtP608.Text = Trim$(txtP608.Text)
   If Len(txtP608.Text) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdP608.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   mServiceOption = "2"
   If Not GetServiceOrder Then
      mMode2 = Initial
      Call SetLocalMode2
      mMode = Initial
      Call SetLocalMode
      Me.Enabled = True
      If txtP608.Enabled Then
         Call txtP608.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If mRecordCount > 0 Then
'      mMode2 = Ready
'   Else
'      mMode2 = Initial
'   End If
'   Call SetLocalMode2
'
'   mMode = Ready
'   Call SetLocalMode
'   Call FillData
   Call RefreshMode

   Me.Enabled = True
   If txtP608.Enabled Then
      Call SetHighLightTextBox(txtP608)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP608_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let Mode(pMode As Enum_ScrMode)
   mMode = pMode
End Property

Public Property Let MachineID(pID() As String)
   maMachineID = pID
End Property

Public Property Let MachineNo(pNo() As String)
   maMachineNo = pNo
End Property

Public Property Let ServiceCode(pSC() As String)
   maServiceCode = pSC
End Property

Public Property Let MeterDefine(pMD() As String)
   maMeterDefine = pMD
End Property

Public Property Let MeterActual(pMA() As String)
   maMeterActual = pMA
End Property

Public Property Let OrgIDRent(pOrgIDRent() As String)
   maOrgIDRent = pOrgIDRent
End Property

Public Property Let OrgCodeScodeRent(pOrgCodeScodeRent() As String)
   maOrgCodeScodeRent = pOrgCodeScodeRent
End Property

Public Property Let OrgIDOwner(pOrgIDOwner() As String)
   maOrgIDOwner = pOrgIDOwner
End Property

Public Property Let OrgCodeScodeOwner(pOrgCodeScodeOwner() As String)
   maOrgCodeScodeOwner = pOrgCodeScodeOwner
End Property

Public Property Let LubricateCycle(pLubricateCycle() As String)
   maLubricateCycle = pLubricateCycle
End Property

Public Property Let ModelCode(pModelCode() As String)
   maModelCode = pModelCode
End Property

Public Property Let SpID(pSpID() As String)
   maSpID = pSpID
End Property

Public Property Let DOH_Count(pCount As Long)
   mRecordCount = pCount
End Property

Public Property Let From322(pBln As Boolean)
   mFrom322 = pBln
End Property

Public Property Let OrderName(name As String)
   mOrderName = name
End Property
