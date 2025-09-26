VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Begin VB.Form frmEMSS321 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS321.frx":0000
   ClientHeight    =   6900
   ClientLeft      =   705
   ClientTop       =   1545
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEditMeter 
      Caption         =   "แก้ไขมิเตอร์สะสม"
      Height          =   300
      Left            =   9000
      TabIndex        =   47
      TabStop         =   0   'False
      Top             =   6540
      Width           =   1400
   End
   Begin VB.CommandButton cmdUpdMeter 
      Caption         =   "UpdMeter"
      Height          =   300
      Left            =   9000
      TabIndex        =   42
      TabStop         =   0   'False
      Top             =   6540
      Width           =   1400
   End
   Begin VB.CommandButton cmdSp2 
      Caption         =   "ประวัติมิเตอร์สะสม"
      Height          =   300
      Left            =   7260
      TabIndex        =   11
      Top             =   6540
      Width           =   1695
   End
   Begin VB.CommandButton cmdSp1 
      Caption         =   "บริการครั้งก่อน/ต่อไป"
      Height          =   300
      Left            =   5400
      TabIndex        =   10
      Top             =   6540
      Width           =   1815
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4260
      TabIndex        =   9
      Top             =   6540
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3120
      TabIndex        =   8
      Top             =   6540
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   12
      Top             =   6540
      Visible         =   0   'False
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบแผน"
      Height          =   300
      Left            =   1980
      TabIndex        =   7
      Top             =   6540
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "สร้างแผนเดือนต่อไป"
      Height          =   300
      Left            =   120
      TabIndex        =   6
      Top             =   6540
      Width           =   1815
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   16
      Top             =   6540
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   5895
      Left            =   0
      TabIndex        =   15
      Top             =   120
      Width           =   11655
      Begin GridEX20.GridEX grdData 
         Height          =   3345
         Left            =   120
         TabIndex        =   0
         Top             =   840
         Width           =   11445
         _ExtentX        =   20188
         _ExtentY        =   5900
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   40
         Column(1)       =   "frmEMSS321.frx":0005
         Column(2)       =   "frmEMSS321.frx":0129
         Column(3)       =   "frmEMSS321.frx":023D
         Column(4)       =   "frmEMSS321.frx":0341
         Column(5)       =   "frmEMSS321.frx":043D
         Column(6)       =   "frmEMSS321.frx":0541
         Column(7)       =   "frmEMSS321.frx":0651
         Column(8)       =   "frmEMSS321.frx":0751
         Column(9)       =   "frmEMSS321.frx":0841
         Column(10)      =   "frmEMSS321.frx":0931
         Column(11)      =   "frmEMSS321.frx":0A21
         Column(12)      =   "frmEMSS321.frx":0B11
         Column(13)      =   "frmEMSS321.frx":0C01
         Column(14)      =   "frmEMSS321.frx":0CF1
         Column(15)      =   "frmEMSS321.frx":0DE1
         Column(16)      =   "frmEMSS321.frx":0ED1
         Column(17)      =   "frmEMSS321.frx":0FC5
         Column(18)      =   "frmEMSS321.frx":10B9
         Column(19)      =   "frmEMSS321.frx":11AD
         Column(20)      =   "frmEMSS321.frx":12A1
         Column(21)      =   "frmEMSS321.frx":1395
         Column(22)      =   "frmEMSS321.frx":1489
         Column(23)      =   "frmEMSS321.frx":157D
         Column(24)      =   "frmEMSS321.frx":1671
         Column(25)      =   "frmEMSS321.frx":1765
         Column(26)      =   "frmEMSS321.frx":1859
         Column(27)      =   "frmEMSS321.frx":194D
         Column(28)      =   "frmEMSS321.frx":1A41
         Column(29)      =   "frmEMSS321.frx":1B35
         Column(30)      =   "frmEMSS321.frx":1C29
         Column(31)      =   "frmEMSS321.frx":1D1D
         Column(32)      =   "frmEMSS321.frx":1E11
         Column(33)      =   "frmEMSS321.frx":1F05
         Column(34)      =   "frmEMSS321.frx":1FF9
         Column(35)      =   "frmEMSS321.frx":20ED
         Column(36)      =   "frmEMSS321.frx":21E1
         Column(37)      =   "frmEMSS321.frx":22D5
         Column(38)      =   "frmEMSS321.frx":23C9
         Column(39)      =   "frmEMSS321.frx":24DD
         Column(40)      =   "frmEMSS321.frx":25ED
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS321.frx":26E9
         FormatStyle(2)  =   "frmEMSS321.frx":2845
         FormatStyle(3)  =   "frmEMSS321.frx":28F5
         FormatStyle(4)  =   "frmEMSS321.frx":29A9
         FormatStyle(5)  =   "frmEMSS321.frx":2A81
         FormatStyle(6)  =   "frmEMSS321.frx":2B39
         ImageCount      =   0
         PrinterProperties=   "frmEMSS321.frx":2C19
      End
      Begin VB.Frame fraEdit 
         BackColor       =   &H00FFFFFF&
         Height          =   1665
         Left            =   120
         TabIndex        =   1
         Top             =   4140
         Width           =   11415
         Begin VB.CommandButton cmdMachineID 
            Caption         =   "..."
            Height          =   300
            Left            =   3300
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   180
            Width           =   300
         End
         Begin EMS.SmartTextBox txtMeterActualTD 
            Height          =   315
            Left            =   1620
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   890
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtObstacle 
            Height          =   300
            Left            =   1620
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   1250
            Width           =   8355
            _ExtentX        =   14737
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
         Begin EMS.SmartTextBox txtMeterDefine 
            Height          =   315
            Left            =   4950
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   885
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtLubricateCycle 
            Height          =   315
            Left            =   4950
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   160
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtModelCode 
            Height          =   315
            Left            =   8160
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   525
            Width           =   1815
            _ExtentX        =   3201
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
         Begin EMS.SmartTextBox txtService 
            Height          =   315
            Left            =   8160
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   890
            Width           =   1815
            _ExtentX        =   3201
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
         Begin MSMask.MaskEdBox mskMachineID 
            Height          =   300
            Left            =   1620
            TabIndex        =   2
            Top             =   180
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdCancelRec 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   10140
            TabIndex        =   14
            Top             =   540
            Width           =   1185
         End
         Begin VB.CommandButton cmdAddRec 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10140
            TabIndex        =   3
            Top             =   180
            Width           =   1185
         End
         Begin VB.CommandButton cmdOKRec 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   10140
            TabIndex        =   5
            Top             =   180
            Width           =   1185
         End
         Begin VB.CommandButton cmdDelRec 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10140
            TabIndex        =   4
            Top             =   540
            Width           =   1185
         End
         Begin EMS.SmartTextBox txtServiceCode 
            Height          =   315
            Left            =   1620
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   525
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtOwner 
            Height          =   315
            Left            =   4950
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   525
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
            Height          =   195
            Left            =   3045
            TabIndex        =   46
            Top             =   525
            Width           =   1860
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสบริการ"
            Height          =   255
            Left            =   720
            TabIndex        =   45
            Top             =   525
            Width           =   855
         End
         Begin VB.Label lblNote 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อุปสรรค"
            Height          =   255
            Left            =   720
            TabIndex        =   38
            Top             =   1250
            Width           =   855
         End
         Begin VB.Label lblMachineRelease 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ทำจริง"
            ForeColor       =   &H00000000&
            Height          =   375
            Left            =   360
            TabIndex        =   37
            Top             =   890
            Width           =   1215
         End
         Begin VB.Label lblMachineBrand 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดบริการ"
            Height          =   255
            Left            =   3930
            TabIndex        =   36
            Top             =   885
            Width           =   975
         End
         Begin VB.Label lblMachineID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   45
            TabIndex        =   35
            Top             =   180
            Width           =   1560
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รอบบริการ"
            Height          =   255
            Left            =   4050
            TabIndex        =   34
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสรูปแบบบริการ"
            Height          =   255
            Left            =   6540
            TabIndex        =   33
            Top             =   525
            Width           =   1575
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บริการโดย"
            Height          =   255
            Left            =   7050
            TabIndex        =   32
            Top             =   885
            Width           =   1065
         End
      End
      Begin VB.Label lblOrgName 
         BackStyle       =   0  'Transparent
         Caption         =   "สำนักทางหลวงที่13(ประจวบคีรีขันธ์)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   1110
         TabIndex        =   41
         Top             =   120
         Width           =   5955
      End
      Begin VB.Label lblSP_Desc 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เครื่องจักรกลชนิดมีมิเตอร์บอกระยะทางเป็นกิโลเมตร"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   6150
         TabIndex        =   40
         Top             =   540
         Width           =   5355
      End
      Begin VB.Label lblOrgCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "000-00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   39
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lblYearMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน ธันวาคม พ.ศ.2546"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   375
         Left            =   7050
         TabIndex        =   17
         Top             =   120
         Width           =   4425
      End
      Begin VB.Shape Shape1 
         Height          =   5895
         Left            =   0
         Top             =   0
         Width           =   11655
      End
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9630
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   6120
      Width           =   1605
      _ExtentX        =   2831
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
   Begin EMS.SmartTextBox txtUpdater 
      Height          =   315
      Left            =   6750
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   6120
      Width           =   1620
      _ExtentX        =   2858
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
   Begin EMS.SmartTextBox txtCreateDate 
      Height          =   315
      Left            =   3630
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   6120
      Width           =   1605
      _ExtentX        =   2831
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
   Begin EMS.SmartTextBox txtCreater 
      Height          =   315
      Left            =   990
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   6120
      Width           =   1620
      _ExtentX        =   2858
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
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   375
      Left            =   5910
      TabIndex        =   25
      Top             =   6120
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   375
      Left            =   8550
      TabIndex        =   24
      Top             =   6120
      Width           =   975
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   375
      Left            =   2790
      TabIndex        =   23
      Top             =   6120
      Width           =   735
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   255
      Left            =   390
      TabIndex        =   22
      Top             =   6120
      Width           =   495
   End
End
Attribute VB_Name = "frmEMSS321"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 50

Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_METER_DEFINE = 2
Private Const CONST_METER_ACTUAL_TD = 3
Private Const CONST_SERVICE_CODE = 4
Private Const CONST_ORG_CODE_SCODE_OWNER = 5

Private Const CONST_TD00 = 5
Private Const CONST_TD01 = CONST_TD00 + 1
Private Const CONST_TD02 = CONST_TD00 + 2
Private Const CONST_TD03 = CONST_TD00 + 3
Private Const CONST_TD04 = CONST_TD00 + 4
Private Const CONST_TD05 = CONST_TD00 + 5
Private Const CONST_TD06 = CONST_TD00 + 6
Private Const CONST_TD07 = CONST_TD00 + 7
Private Const CONST_TD08 = CONST_TD00 + 8
Private Const CONST_TD09 = CONST_TD00 + 9
Private Const CONST_TD10 = CONST_TD00 + 10
Private Const CONST_TD11 = CONST_TD00 + 11
Private Const CONST_TD12 = CONST_TD00 + 12
Private Const CONST_TD13 = CONST_TD00 + 13
Private Const CONST_TD14 = CONST_TD00 + 14
Private Const CONST_TD15 = CONST_TD00 + 15
Private Const CONST_TD16 = CONST_TD00 + 16
Private Const CONST_TD17 = CONST_TD00 + 17
Private Const CONST_TD18 = CONST_TD00 + 18
Private Const CONST_TD19 = CONST_TD00 + 19
Private Const CONST_TD20 = CONST_TD00 + 20
Private Const CONST_TD21 = CONST_TD00 + 21
Private Const CONST_TD22 = CONST_TD00 + 22
Private Const CONST_TD23 = CONST_TD00 + 23
Private Const CONST_TD24 = CONST_TD00 + 24
Private Const CONST_TD25 = CONST_TD00 + 25
Private Const CONST_TD26 = CONST_TD00 + 26
Private Const CONST_TD27 = CONST_TD00 + 27
Private Const CONST_TD28 = CONST_TD00 + 28
Private Const CONST_TD29 = CONST_TD00 + 29
Private Const CONST_TD30 = CONST_TD00 + 30
Private Const CONST_TD31 = CONST_TD00 + 31


Private Const CONST_SERVICE_TH_NAME = 37
Private Const CONST_MODEL_CODE = 38
Private Const CONST_LUBRICATE_CYCLE = 39
Private Const CONST_OBSTACLE = 40

Private Const CONST_CREATE_USER = 41
Private Const CONST_CREATE_DATE = 42
Private Const CONST_UPDATE_USER = 43
Private Const CONST_UPDATE_DATE = 44
Private Const CONST_DOH_ID = 45
Private Const CONST_SERVICE_TABLE_ID = 46
Private Const CONST_METER_LAST_DATE = 47
Private Const CONST_ORG_PRV_OPERATE = 48
Private Const CONST_T31 = 49

Private mForce As String
Private mMeterDefine As String
Private mServiceCode As String
Private mOrgID_Owner As String
Private mOrgCodeScode_Owner As String
Private mModelCode As String
Private mLubricateCycle As String

Private mYEAR_MONTH As String
Private mPlanOrgID As String
Private mSpId As String

Private mMaxDay As Long
Private mstrYearMonth As String
Private mstrSP_Desc As String
Private mstrOrgName As String
Private mstrOrgCode As String

Private mPlanID As String
Private mDOH_ID As String

Private mRefreshPlanFlag As Boolean
Private mMode2 As Enum_ScrMode
Private mMode As Enum_ScrMode
Private mRecordCount As Long

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS321"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "จัดทำแผนบริการหล่อลื่น"

Private Const DATE_RANGE1 = "1 - 8"
Private Const DATE_RANGE2 = "9 - 16"
Private Const DATE_RANGE3 = "17 - 24"
Private Const DATE_RANGE4 = "25 - 31"
Private mPrintDateRange As String
Private mPrintMonth As String
Private mPrintYear As String
Private mMonth As String

Private Sub cmdAddRec_Click()
On Error GoTo ErrHandle
   
   mMode = Edit
   mMode2 = Add
   Call SetLocalMode
   Call SetLocalMode2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelRec_Click()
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

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If MsgBox(GetMsg(Delete_Data_Confirm, "แผนบริการ"), vbQuestion + vbDefaultButton2 + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not Validate_DeletePlan Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeletePlan Then
      GoTo BEFORE_EXIT
   End If
   
   mPlanID = ""
   mCArray.Clear
   mCGridEx.Rebind
   
   mMode = Initial
   mMode2 = Initial
   Call SetLocalMode
   Call SetLocalMode2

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

Private Function Validate_DeletePlan() As Boolean
On Error GoTo ErrHandle

   Validate_DeletePlan = False
   
   If Len(mPlanID) = 0 Then
      MsgBox GetMsg(Missing_Data, " PLAN_ID"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   Validate_DeletePlan = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DeletePlan")
   err.Raise gErrhandler.LastErrNo, "Validate_DeletePlan", gErrhandler.LastErrMsg
End Function

Private Function DeletePlan() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long

   DeletePlan = False
   
   strServiceName = "E3_DelPlan"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PLAN_ID", mPlanID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePlan = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePlan")
   err.Raise gErrhandler.LastErrNo, "DeletePlan", gErrhandler.LastErrMsg
End Function

Private Sub cmdDelRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long

   lngRow = grdData.RowIndex(grdData.row)

   If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกลออกจากแผนบริการ"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not Validate_DelatePlanEquip Then
      GoTo BEFORE_EXIT
   End If

   If Not DeletePlanEquip Then
      GoTo BEFORE_EXIT
   End If
   
   Call FillData
   
   If Not RefreshPlan Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount > 0 Then
      grdData.row = lngRow
   Else
      mMode = Initial
   End If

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

Private Function Validate_DelatePlanEquip() As Boolean
On Error GoTo ErrHandle


   Validate_DelatePlanEquip = False
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(mPlanID) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Validate_DelatePlanEquip = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DelatePlanEquip")
   err.Raise gErrhandler.LastErrNo, "Validate_DelatePlanEquip", gErrhandler.LastErrMsg
End Function

Private Function DeletePlanEquip() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String

   DeletePlanEquip = False
   
   strServiceName = "E3_DelPlanEquip"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PLAN_ID", mPlanID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePlanEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePlanEquip")
   err.Raise gErrhandler.LastErrNo, "DeletePlanEquip", gErrhandler.LastErrMsg
End Function

Private Function ValidateInsertPlanEquip() As Boolean
On Error GoTo ErrHandle
   
   ValidateInsertPlanEquip = False
   
   If Not Validate_MskMachine(mskMachineID, True, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineID.Enabled Then
         mskMachineID.SetFocus
      ElseIf cmdMachineID.Enabled Then
         cmdMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateInsertPlanEquip = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateInsertPlanEquip")
   err.Raise gErrhandler.LastErrNo, "ValidateInsertPlanEquip", gErrhandler.LastErrMsg
End Function

Private Sub cmdEditMeter_Click()
On Error GoTo ErrHandle

   Dim Frm As frmEMSS373
   
   Set Frm = New frmEMSS373
   Frm.DohNo = mCArray(grdData.row, CONST_DOH_NO)
   Frm.PlanId = mPlanID
   Frm.show vbModal
   
   If Not Frm.Success Then
      GoTo BEFORE_EXIT
   End If
   
   If Not RefreshPlan Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Set Frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditMeter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineID_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   SelectDOH = False

   Dim strNo As String

   'frmEMSS_301.OwnerOrg = True
   frmEMSS_301.LockOrg = True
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
      mskMachineID.Text = frmEMSS_301.gDOH_NO

      If Not UpdatePlanEquipMeter Then
         GoTo BEFORE_EXIT
      End If
      If Not GetPlanEquip Then
         GoTo BEFORE_EXIT
      End If
      
   End If
   Unload frmEMSS_301

   SelectDOH = True

BEFORE_EXIT:
   Unload frmEMSS_301
   Me.Enabled = True
   If mskMachineID.Enabled Then
      mskMachineID.SetFocus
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

   Dim strID As String
   Dim strWarningFlag As String
   Dim strMsgThai As String

   If Not ValidateInsertPlanEquip Then
      GoTo BEFORE_EXIT
   End If

   strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO)

   If mMode2 = Add Then
   
      If Len(txtServiceCode.Text) = 0 Then
         If Not UpdatePlanEquipMeter Then
            GoTo BEFORE_EXIT
         End If
         If Not GetPlanEquip Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      mForce = "N"
      If Not InsertPlanEquip(strWarningFlag, strMsgThai) Then
         GoTo BEFORE_EXIT
      End If
      If strWarningFlag = "Y" Then
         If MsgBox(strMsgThai & vbCrLf & "ต้องการเพิ่มเครื่องจักรกลนี้เข้าแผนหรือไม่", vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
            mForce = "Y"
            If Not InsertPlanEquip(strWarningFlag, strMsgThai) Then
               GoTo BEFORE_EXIT
            End If
         Else
            GoTo BEFORE_EXIT
         End If
      End If
      
      Call SetFocusGrid(strID)
      Call FillData
      
      If Not RefreshPlan Then
         GoTo BEFORE_EXIT
      End If
      
   End If
   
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

Public Function RefreshPlan(Optional pSetFocus As Boolean = True) As Boolean
On Error GoTo ErrHandle

   RefreshPlan = False
   
   Call ClearText
   Call ClearMsk_DOH_Code(mskMachineID)

   If Not UpdatePlanMeter Then
      GoTo BEFORE_EXIT
   End If

   If Not GetPlan Then
      mMode2 = Initial
      mMode = Initial
      Call SetLocalMode2
      Call SetLocalMode
      GoTo BEFORE_EXIT
   End If
      
   If mRecordCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2
   
   mMode = Ready
   Call SetLocalMode
   
   If mPlanOrgID <> gUser.ORG_ID Then
      cmdDelete.Enabled = False
      'cmdPrint.Enabled = False
      cmdSp1.Enabled = False
      cmdSp2.Enabled = False
      cmdAddRec.Enabled = False
      cmdDelRec.Enabled = False
   End If
   
   If pSetFocus Then
      Me.Enabled = True
      If grdData.Enabled Then
         grdData.SetFocus
      End If
   End If
   
   RefreshPlan = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshPlan")
   err.Raise gErrhandler.LastErrNo, "RefreshPlan", gErrhandler.LastErrMsg
End Function

Private Function InsertPlanEquip(ByRef pWarnFlag As String, ByRef pMsgThai As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strID As String
   Dim strMsgThai As String

   InsertPlanEquip = False
   
   strServiceName = "E3_InsPlanEquip"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mOrgID_Owner) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PLAN_ID", mPlanID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "METER_DEFINE", mMeterDefine) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_CODE", mServiceCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FORCE", mForce) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", mModelCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "LUBRICATE_CYCLE", mLubricateCycle) Then
      GoTo BEFORE_EXIT
   End If
 
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout, , strMsgThai) Then
      GoTo BEFORE_EXIT
   End If
   
   pMsgThai = strMsgThai
   pWarnFlag = gSASc.SASDGetValue(lngSout, "WARNING_FLAG")

   InsertPlanEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPlanEquip")
   err.Raise gErrhandler.LastErrNo, "InsertPlanEquip", gErrhandler.LastErrMsg
End Function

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
   
   strNo = Format_Machine(mskMachineID, False)
      
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strNo) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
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
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long

   GetPlanEquip = False
   
   strServiceName = "E3_GetPlanEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(Trim$(mskMachineID.Text), False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", mSpId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "OWNER_ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "หมายเลขเครื่องจักรกล") Then
      GoTo BEFORE_EXIT
   End If

   mMeterDefine = gSASc.SASDGetValue(lngSout, "METER_DEFINE")
   mServiceCode = gSASc.SASDGetValue(lngSout, "SERVICE_CODE")
   mOrgID_Owner = gSASc.SASDGetValue(lngSout, "ORG_ID_OWNER")
   mOrgCodeScode_Owner = gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_OWNER")
   mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")

   txtMeterDefine.Text = mMeterDefine
   txtServiceCode.Text = mServiceCode
   txtOwner.Text = Format_OrgAddress(mOrgCodeScode_Owner)
   
   mLubricateCycle = gSASc.SASDGetValue(lngSout, "LUBRICATE_CYCLE")
   mModelCode = gSASc.SASDGetValue(lngSout, "MODEL_CODE")
   txtLubricateCycle.Text = mLubricateCycle
   txtModelCode.Text = mModelCode
   txtService.Text = gSASc.SASDGetValue(lngSout, "SERVICE_TH_NAME")

   GetPlanEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPlanEquip")
   err.Raise gErrhandler.LastErrNo, "GetPlanEquip", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectPlan Then
      GoTo BEFORE_EXIT
   End If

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

Private Function SelectPlan() As Boolean
On Error GoTo ErrHandle

   Dim strMonth As String
   Dim lngMonth As Long
   Dim lngYear As Long
   Dim strYear As String
   Dim lngMaxDay As Long
   Dim i As Long

   SelectPlan = False

   frmEMSS321s.ModeAdd = False
   frmEMSS321s.show vbModal
   If frmEMSS321s.HaveSelect Then
      
      With frmEMSS321s
         mYEAR_MONTH = .Year_Month
         mPlanOrgID = .PlanOrgID
         mSpId = .SpID
         mstrOrgCode = .PlanOrgCode & "-" & .PlanOrgSubCode
         mstrOrgName = .PlanOrgName
      End With
      Unload frmEMSS321s
      
      strYear = Left$(mYEAR_MONTH, 4)
      lngYear = val(strYear)
      lngMonth = val(Right$(mYEAR_MONTH, 2))
      If lngMonth > 0 And lngMonth <= 12 Then
         strMonth = LongMonthTH(lngMonth)
      End If
         
      mMaxDay = GetMaxDay(lngMonth, lngYear - 543)
         
      '/* for print report
      mPrintMonth = strMonth
      mPrintYear = strYear
      mMonth = CStr(lngMonth)
      '*/
         
      'mYEAR_MONTH = Format$(lngYear, "0000") & Format$(lngMonth, "00")
      mstrYearMonth = "ประจำเดือน " & strMonth & " พ.ศ. " & strYear
      mstrSP_Desc = GetSP_DESC(val(mSpId))

      Call InitGrid

      If Not RefreshPlan Then
         GoTo BEFORE_EXIT
      End If
      
   Else
      Unload frmEMSS321s
   End If

   SelectPlan = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPlan")
   err.Raise gErrhandler.LastErrNo, "SelectPlan", gErrhandler.LastErrMsg
End Function

Private Sub cmdSp1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call GetLastService

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSp1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetLastService()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   frmEMSS321a.YearMonth = mYEAR_MONTH
   frmEMSS321a.PlanId = mPlanID
   frmEMSS321a.MeterLastT = mCArray.data(grdData.RowIndex(grdData.row), CONST_T31)
   frmEMSS321a.DohID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   frmEMSS321a.DohNo = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO)
   frmEMSS321a.ServiceTableID = mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_TABLE_ID)
   frmEMSS321a.show vbModal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLastService")
   err.Raise gErrhandler.LastErrNo, "GetLastService", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSp2_Click()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   frmEMSS321b.letDohID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   frmEMSS321b.letDohNo = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO)
   frmEMSS321b.letYear = mPrintYear
   frmEMSS321b.letMonth = mMonth
   frmEMSS321b.show vbModal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSp2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUpdMeter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not UpdatePlanMeter Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdMeter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
   If mRefreshPlanFlag Then
      Call RefreshPlan
      mRefreshPlanFlag = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not CreatePlan Then
      GoTo BEFORE_EXIT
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

Private Function CreatePlan() As Boolean
On Error GoTo ErrHandle

   Dim strMonth As String
   Dim lngMonth As Long
   Dim lngYear As Long
   Dim strYear As String
   Dim blnHaveSelect As Boolean

   CreatePlan = False

   frmEMSS321s.ModeAdd = True
   frmEMSS321s.show vbModal
   blnHaveSelect = frmEMSS321s.HaveSelect
   If blnHaveSelect Then
      With frmEMSS321s
         mYEAR_MONTH = .Year_Month
         mPlanOrgID = .PlanOrgID
         mSpId = .SpID
         mstrOrgCode = .PlanOrgCode
         mstrOrgName = .PlanOrgName
      End With
      strYear = Left$(mYEAR_MONTH, 4)
      lngYear = val(strYear)
      lngMonth = val(Right$(mYEAR_MONTH, 2))
      If lngMonth > 0 And lngMonth < 13 Then
         strMonth = LongMonthTH(lngMonth)
      End If
      mYEAR_MONTH = Format$((lngYear), "0000") & Format$(lngMonth, "00")
      mstrYearMonth = "ประจำเดือน " & strMonth & " พ.ศ. " & strYear
      mstrSP_Desc = GetSP_DESC(val(mSpId))
   End If
   Unload frmEMSS321s
   
   If Len(mYEAR_MONTH) > 0 And Len(mPlanOrgID) > 0 And Len(mSpId) > 0 And blnHaveSelect Then
      'mPlanID = ""
      If Not InsertPlan Then
         GoTo BEFORE_EXIT
      End If
      If Not UpdatePlanMeter Then
         GoTo BEFORE_EXIT
      End If
      If Not UpdatePlanMeterIns Then
         GoTo BEFORE_EXIT
      End If
            
      mMode = Initial
      Call SetLocalMode
      mMode2 = Initial
      Call SetLocalMode2
      
      If blnHaveSelect Then
         mMaxDay = GetMaxDay(lngMonth, lngYear - 543)
         Call InitGrid
      End If

      If Not GetPlan Then
'         mMode = Initial
'         Call SetLocalMode
'         mMode2 = Initial
'         Call SetLocalMode2
         GoTo BEFORE_EXIT
      End If
      'for print
      mPrintMonth = strMonth
      mPrintYear = strYear
      
      mMode = Ready
      Call SetLocalMode
      
      If mRecordCount > 0 Then
         mMode2 = Ready
      End If
      Call SetLocalMode2
      
   End If

   CreatePlan = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CreatePlan")
   err.Raise gErrhandler.LastErrNo, "CreatePlan", gErrhandler.LastErrMsg
End Function

Private Function UpdatePlanMeter() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngRetCode As Long

   UpdatePlanMeter = False
   
   strServiceName = "E3_UpdPlanMeter"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(mPlanID) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "PLAN_ID", mPlanID) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "2") Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYEAR_MONTH) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "PLAN_ORG_ID", mPlanOrgID) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "SP_ID", mSpId) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout, lngRetCode, , , "แผนบริการหล่อลื่น") Then
      If lngRetCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      End If
   End If

   UpdatePlanMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePlanMeter")
   err.Raise gErrhandler.LastErrNo, "UpdatePlanMeter", gErrhandler.LastErrMsg
End Function

Private Function UpdatePlanMeterIns() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   UpdatePlanMeterIns = False
   
   strServiceName = "E3_UpdPlanMeterIns"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYEAR_MONTH) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mPlanOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", mSpId) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePlanMeterIns = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePlanMeterIns")
   err.Raise gErrhandler.LastErrNo, "UpdatePlanMeterIns", gErrhandler.LastErrMsg
End Function

Private Function InsertPlan() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strID As String

   InsertPlan = False
   
   strServiceName = "E3_InsPlan"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYEAR_MONTH) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", mSpId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertPlan = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPlan")
   err.Raise gErrhandler.LastErrNo, "InsertPlan", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

Private Function PrintReport(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF301
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
  
   
   Call clsReport.AddParam(mstrOrgCode, "ORG_CODE")
   Call clsReport.AddParam(mstrOrgName, "ORG_NAME")
   Call clsReport.AddParam(mPrintDateRange, "PRINT_DATE")
   Call clsReport.AddParam(mPrintMonth, "PRINT_MONTH")
   Call clsReport.AddParam(mPrintYear, "PRINT_YEAR")
   
   Call clsReport.AddParam(mYEAR_MONTH, "YEAR_MONTH")
   Call clsReport.AddParam(mPlanOrgID, "PLAN_ORG_ID")
   Call clsReport.AddParam(mSpId, "SP_ID")
      
      
   If Not clsReport.Prints(ErrCode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Function SelectPrintDateRange() As Boolean
On Error GoTo ErrHandle
Dim ErrCode As Long

   SelectPrintDateRange = False

   frmEMSS321p.Year_Month = mYEAR_MONTH
   frmEMSS321p.show vbModal
   
   If frmEMSS321p.SelectPrint Then
      mPrintDateRange = frmEMSS321p.DateRange
      Unload frmEMSS321p
      
      If Not PrintReport(ErrCode) Then GoTo BEFORE_EXIT
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
      
   Else
      Unload frmEMSS321p
   End If

   SelectPrintDateRange = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPrintDateRange")
   err.Raise gErrhandler.LastErrNo, "SelectPrintDateRange", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectPrintDateRange
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSp1.tag = "NEXT-SERVICE"
   cmdSp2.tag = "METER-HISTORY"
   cmdAddRec.tag = "ADD-EQUIP"
   cmdDelRec.tag = "DEL-EQUIP"
   cmdEditMeter.tag = "EDIT-METER"
   
'   Frame1.BackColor = COLOR_TAB_PANEL
'   fraEdit.BackColor = COLOR_TAB_PANEL
   
   Call InitForm_Style(Me)
   Call InitGrid
   
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineID.Mask = gConstMachineMask8
   ElseIf gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mskMachineID.Mask = gConstMachineMask9
   End If
   
   mMode = Initial
   Call SetLocalMode
   mMode2 = Initial
   Call SetLocalMode2

'--------------------------------------------------------------
cmdUpdMeter.Visible = Not PRODUCTION_MODE
'--------------------------------------------------------------


   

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
   
   Set mLock = Nothing
   Set frmEMSS321 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetPlan() As Boolean
On Error GoTo ErrHandle

   GetPlan = False

   Dim i As Long
   Dim j As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strTempD As String
   Dim strTempT As String

   GetPlan = False
   
   strServiceName = "E3_GetPlan"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYEAR_MONTH) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PLAN_ORG_ID", mPlanOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", mSpId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, , True, "แผนบริการหล่อลื่น") Then
      GoTo BEFORE_EXIT
   End If

'   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, , False) Then
'      GoTo BEFORE_EXIT
'   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   mPlanID = SASDGetValue(gSASc, lngSout, "PLAN_ID")
   txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1

      pData(CONST_NO) = CStr(i)
      pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow), True)
      pData(CONST_METER_DEFINE) = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE_T", lngRow)
      strTempD = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_D", lngRow)
      strTempT = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_T", lngRow)
'      If strTempD <> strTempT Then
'         pData(CONST_METER_ACTUAL_TD) = "(" & strTempD & ") " & strTempT
'      Else
'         pData(CONST_METER_ACTUAL_TD) = strTempT
'      End If
      pData(CONST_METER_ACTUAL_TD) = FormatMeter(strTempT, strTempD, mSpId)
      
      pData(CONST_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      pData(CONST_ORG_CODE_SCODE_OWNER) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow), True)
      
      For j = 1 To 31
         
         strTempD = SASDGetValue_Array(gSASc, lngSout, "D" & Format$(CStr(j), "00"), lngRow)
         strTempT = SASDGetValue_Array(gSASc, lngSout, "T" & Format$(CStr(j), "00"), lngRow)
'         If strTempD <> strTempT Then
'            pData(CONST_TD00 + j) = "(" & strTempD & ") " & strTempT
'         Else
'            pData(CONST_TD00 + j) = strTempT
'         End If
         pData(CONST_TD00 + j) = FormatMeter(strTempT, strTempD, mSpId)
         
      Next j
      
      pData(CONST_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "MODEL_CODE", lngRow)
      pData(CONST_LUBRICATE_CYCLE) = SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow)
      
      pData(CONST_SERVICE_TH_NAME) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TH_NAME", lngRow)
      pData(CONST_OBSTACLE) = SASDGetValue_Array(gSASc, lngSout, "OBSTACLE", lngRow)
      
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = SASDGetValue_Array(gSASc, lngSout, "CREATE_DATE", lngRow)
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATE", lngRow)
      
      pData(CONST_SERVICE_TABLE_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_ID", lngRow)
      pData(CONST_METER_LAST_DATE) = SASDGetValue_Array(gSASc, lngSout, "METER_LAST_DATE", lngRow)
      pData(CONST_ORG_PRV_OPERATE) = SASDGetValue_Array(gSASc, lngSout, "ORG_PRV_OPERATE", lngRow)
      pData(CONST_T31) = SASDGetValue_Array(gSASc, lngSout, "T31", lngRow)

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   GetPlan = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPlan")
   err.Raise gErrhandler.LastErrNo, "GetPlan", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Dim lngMaxDay As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กำหนดบริการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ทำจริง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 4, jgexAlignCenter)
   
   For i = 1 To 31
      If i > mMaxDay And mMaxDay > 0 Then
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่" & CStr(i), 2, jgexAlignRight, , 0, False)
      Else
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่" & CStr(i), 2, jgexAlignRight)
      End If
   Next i

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยบริการ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรูปแบบบริการหล่อลื่น", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รอบบริการหล่อลื่น", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อุปสรรค", 5, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CREATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CREATE_DATE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UPDATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UPDATE_DATE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_TABLE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "METER_LAST_DATE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_PRV_OPERATE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "T31", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call GetLastService

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   mskMachineID.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO)
   mDOH_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   mMeterDefine = mCArray.data(grdData.RowIndex(grdData.row), CONST_METER_DEFINE)
   mServiceCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_CODE)
   mOrgCodeScode_Owner = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_CODE_SCODE_OWNER)
   mLubricateCycle = mCArray.data(grdData.RowIndex(grdData.row), CONST_LUBRICATE_CYCLE)
   mModelCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_MODEL_CODE)
   
   txtServiceCode.Text = mServiceCode
   'txtMachineBrand.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST)
   txtMeterActualTD.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_METER_ACTUAL_TD)
   txtMeterDefine.Text = mMeterDefine
   'txtMachineRelease.Text = mCArray.data(grdData.RowIndex(grdData.Row), CONST_UNIT_SNAME)
   txtOwner.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_CODE_SCODE_OWNER)
   txtObstacle.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_OBSTACLE)
   txtService.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_TH_NAME)
   
   txtModelCode.Text = mModelCode
   txtLubricateCycle.Text = mLubricateCycle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub lblOrgCode_Change()
On Error GoTo ErrHandle

   lblOrgName.Left = lblOrgCode.Left + lblOrgCode.Width + 20

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "lblOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_Change()
On Error GoTo ErrHandle

   'If mMode2 = Ready Then
      Call ClearText
   'End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskMachineID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(mskMachineID, True, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineID.Enabled Then
         mskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdatePlanEquipMeter Then
      Me.Enabled = True
      If mskMachineID.Enabled Then
         'Call SetHighLightMaskEdBox(mskMachineID)
         mskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPlanEquip Then
      Me.Enabled = True
      If mskMachineID.Enabled Then
      '   Call SetHighLightMaskEdBox(mskMachineID)
         mskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   If mskMachineID.Enabled Then
      Call SetHighLightMaskEdBox(mskMachineID)
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RemovePlan()
On Error GoTo ErrHandle

   Dim lngRow As Long

   lngRow = grdData.RowIndex(grdData.row)
   mCArray.Remove grdData.RowIndex(grdData.row)
   Call RefreshGridNo
   grdData.row = lngRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemovePlan")
   err.Raise gErrhandler.LastErrNo, "RemovePlan", gErrhandler.LastErrMsg
End Sub

Private Sub RefreshGridNo()
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 1 To mCArray.ItemCount
      mCArray.data(grdData.RowIndex(grdData.row), CONST_NO) = CStr(i)
   Next i
   
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshGridNo")
   err.Raise gErrhandler.LastErrNo, "RefreshGridNo", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   If mMode = Initial Then

      lblYearMonth.Caption = "ประจำเดือน " & space(15) & " พ.ศ. " & space(4)
      lblSP_Desc.Caption = "ชนิดเครื่องจักรกล"
      lblOrgCode.Caption = ""
      lblOrgName.Caption = "ศูนย์เครื่องจักรกล"

      fraEdit.Enabled = False
      
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdSp1.Enabled = cBoolTag(cmdSp1.tag)
      cmdSp2.Enabled = cBoolTag(cmdSp2.tag)
      
      cmdAdd.Visible = True
      cmdDelete.Visible = False
      cmdSearch.Visible = True
      cmdPrint.Visible = False
      cmdSp1.Visible = False
      cmdSp2.Visible = False
      cmdEditMeter.Visible = False
      
      fraEdit.Enabled = False
      cmdAddRec.Enabled = False
      cmdDelRec.Enabled = False
      
      txtCreater.Text = ""
      txtCreateDate.Text = ""
      txtUpdater.Text = ""
      txtUpdateDate.Text = ""
      
   ElseIf mMode = Ready Then
      
      lblYearMonth.Caption = mstrYearMonth
      lblSP_Desc.Caption = mstrSP_Desc
      lblOrgCode.Caption = mstrOrgCode
      lblOrgName.Caption = mstrOrgName
      
      fraEdit.Enabled = True
      
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      If mRecordCount > 0 Then
         cmdSp1.Enabled = cBoolTag(cmdSp1.tag)
         cmdSp2.Enabled = cBoolTag(cmdSp2.tag)
         cmdEditMeter.Enabled = cBoolTag(cmdEditMeter.tag)
      Else
         cmdSp1.Enabled = False
         cmdSp2.Enabled = False
         cmdEditMeter.Enabled = False
      End If
      
      cmdAdd.Visible = True
      cmdDelete.Visible = True
      cmdSearch.Visible = True
      cmdPrint.Visible = True
      cmdSp1.Visible = True
      cmdSp2.Visible = True
      cmdEditMeter.Visible = True
   
      fraEdit.Enabled = True
      cmdAddRec.Enabled = cBoolTag(cmdAddRec.tag)
      cmdDelRec.Enabled = cBoolTag(cmdDelRec.tag)
   
   ElseIf mMode = Edit Then
   
      fraEdit.Enabled = True
      
      cmdAdd.Enabled = False
      cmdDelete.Enabled = False
      cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdSp1.Enabled = False
      cmdSp2.Enabled = False
      cmdEditMeter.Enabled = False
      
      cmdAdd.Visible = True
      cmdDelete.Visible = True
      cmdSearch.Visible = True
      cmdPrint.Visible = True
      cmdSp1.Visible = True
      cmdSp2.Visible = True
      cmdEditMeter.Visible = True
   
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode2()
On Error GoTo ErrHandle

   If mMode2 = Add Then
   
      grdData.Enabled = False
      
      cmdOKRec.Visible = True
      cmdCancelRec.Visible = True
      cmdAddRec.Visible = False
      cmdDelRec.Visible = False
      cmdExit.Visible = False
      
      mskMachineID.Enabled = True
      cmdMachineID.Enabled = True
      
      Call ClearMsk_DOH_Code(mskMachineID)
      Call ClearText
      
      Me.Enabled = True
      If mskMachineID.Enabled Then
         mskMachineID.SetFocus
      End If
      
   ElseIf mMode2 = Initial Then
   
      grdData.Enabled = False
   
      cmdOKRec.Visible = False
      cmdCancelRec.Visible = False
      cmdAddRec.Visible = True
      cmdDelRec.Visible = False
      cmdExit.Visible = True
      
      mskMachineID.Enabled = False
      cmdMachineID.Enabled = False
      cmdSp1.Enabled = False
      
      Call ClearMsk_DOH_Code(mskMachineID)
      Call ClearText
      
   ElseIf mMode2 = Ready Then
      
      grdData.Enabled = True
   
      cmdOKRec.Visible = False
      cmdCancelRec.Visible = False
      cmdAddRec.Visible = True
      cmdDelRec.Visible = True
      cmdExit.Visible = True
      cmdSp1.Enabled = cBoolTag(cmdSp1.tag)
      
      mskMachineID.Enabled = False
      cmdMachineID.Enabled = False
      
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode2")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode2", gErrhandler.LastErrMsg
End Sub

Private Sub ClearText(Optional pExceptHeadData As Boolean = True)
On Error GoTo ErrHandle

   Dim ctl As control

   For Each ctl In Me
      If TypeOf ctl Is SmartTextBox Then
         If pExceptHeadData And (ctl.name = "txtCreater" Or ctl.name = "txtCreateDate" Or ctl.name = "txtUpdater" Or ctl.name = "txtUpdateDate") Then
            
         Else
            ctl.Text = ""
         End If
      End If
   Next ctl
   
   mMeterDefine = ""
   mServiceCode = ""
   mOrgID_Owner = ""
   mOrgCodeScode_Owner = ""
   mDOH_ID = ""
   mModelCode = ""
   mLubricateCycle = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearText")
   err.Raise gErrhandler.LastErrNo, "ClearText", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid(pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   lngResult = mCArray.FindItem(CONST_DOH_NO, pID)
   If lngResult > 0 Then
      grdData.row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Public Property Let RefreshPlanFlag(pBln As Boolean)
   mRefreshPlanFlag = pBln
End Property
