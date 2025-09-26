VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS332 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS332.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraPart 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   4575
      Left            =   60
      TabIndex        =   49
      Top             =   1500
      Width           =   11650
      Begin VB.CommandButton cmdView104 
         Caption         =   "ดูรายละเอียด/คืนอะไหล่"
         Height          =   300
         Left            =   9120
         TabIndex        =   13
         Top             =   4140
         Width           =   2385
      End
      Begin VB.CommandButton cmd104 
         Caption         =   "จัดทำใบเบิก-จ่ายอะไหล่"
         Height          =   300
         Left            =   120
         TabIndex        =   11
         Top             =   4140
         Width           =   2355
      End
      Begin GridEX20.GridEX grdDataPart 
         Height          =   3915
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   11385
         _ExtentX        =   20082
         _ExtentY        =   6906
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
         ColumnsCount    =   8
         Column(1)       =   "frmEMSS332.frx":0005
         Column(2)       =   "frmEMSS332.frx":0129
         Column(3)       =   "frmEMSS332.frx":0231
         Column(4)       =   "frmEMSS332.frx":0335
         Column(5)       =   "frmEMSS332.frx":043D
         Column(6)       =   "frmEMSS332.frx":0535
         Column(7)       =   "frmEMSS332.frx":0635
         Column(8)       =   "frmEMSS332.frx":0735
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS332.frx":0841
         FormatStyle(2)  =   "frmEMSS332.frx":0921
         FormatStyle(3)  =   "frmEMSS332.frx":0A7D
         FormatStyle(4)  =   "frmEMSS332.frx":0B2D
         FormatStyle(5)  =   "frmEMSS332.frx":0BE1
         FormatStyle(6)  =   "frmEMSS332.frx":0CB9
         ImageCount      =   0
         PrinterProperties=   "frmEMSS332.frx":0D71
      End
      Begin VB.Frame fraPart1 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   435
         Left            =   2640
         TabIndex        =   87
         Top             =   4080
         Width           =   4395
         Begin VB.CheckBox chk104 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โดยดึงรายการอะไหล่จากรูปแบบบริการที่กำหนด"
            Height          =   315
            Left            =   90
            TabIndex        =   12
            Top             =   60
            Width           =   3795
         End
      End
   End
   Begin VB.Frame fraEng 
      BackColor       =   &H00E8EFE0&
      Height          =   4605
      Left            =   60
      TabIndex        =   46
      Top             =   1500
      Width           =   11650
      Begin VB.Frame Frame1 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   405
         Left            =   7830
         TabIndex        =   91
         Top             =   2200
         Width           =   3645
         Begin VB.OptionButton optEng_Y 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โดยให้บริการ"
            Height          =   285
            Left            =   0
            TabIndex        =   31
            Top             =   60
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   1365
         End
         Begin VB.OptionButton optEng_N 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โดยไม่สามารถให้บริการ"
            Height          =   285
            Left            =   1560
            TabIndex        =   32
            Top             =   60
            Visible         =   0   'False
            Width           =   2025
         End
      End
      Begin VB.CheckBox chkDocStatus 
         BackColor       =   &H00E8EFE0&
         Caption         =   "บันทึกปิดงาน"
         Height          =   195
         Left            =   6480
         TabIndex        =   29
         Top             =   2280
         Width           =   1335
      End
      Begin VB.Frame fraEng2 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อเสนอแนะ"
         Height          =   1995
         Left            =   6480
         TabIndex        =   26
         Top             =   160
         Width           =   5055
         Begin VB.CheckBox chkFlagForE4 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ส่งข้อเสนอแนะไประบบซ่อมบำรุง"
            Height          =   195
            Left            =   210
            TabIndex        =   28
            Top             =   1680
            Width           =   2715
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   840
            Left            =   180
            TabIndex        =   27
            Top             =   240
            Width           =   4725
            _ExtentX        =   7541
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.ComboSelect cboServiceBossName 
            Height          =   315
            Left            =   2130
            TabIndex        =   93
            Top             =   1140
            Width           =   2760
            _ExtentX        =   4868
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
         Begin VB.Label lblMan4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าหน่วยบริการหล่อลื่น"
            Height          =   195
            Left            =   210
            TabIndex        =   58
            Top             =   1200
            Width           =   1875
         End
      End
      Begin VB.Frame fraEng1 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้ซ่อม"
         Height          =   4305
         Left            =   60
         TabIndex        =   14
         Top             =   160
         Width           =   6375
         Begin VB.CommandButton cmdCardID 
            Caption         =   "..."
            Height          =   315
            Left            =   2880
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   3450
            Width           =   365
         End
         Begin VB.ComboBox cboMin 
            Height          =   315
            Left            =   2220
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   3810
            Width           =   615
         End
         Begin EMS.SmartTextBox txtHour 
            Height          =   315
            Left            =   1200
            TabIndex        =   19
            Top             =   3810
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999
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
         Begin GridEX20.GridEX grdDataEng 
            Height          =   2595
            Left            =   120
            TabIndex        =   15
            Top             =   240
            Width           =   6135
            _ExtentX        =   10821
            _ExtentY        =   4577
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
            ColumnsCount    =   4
            Column(1)       =   "frmEMSS332.frx":0F49
            Column(2)       =   "frmEMSS332.frx":106D
            Column(3)       =   "frmEMSS332.frx":1175
            Column(4)       =   "frmEMSS332.frx":127D
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS332.frx":1379
            FormatStyle(2)  =   "frmEMSS332.frx":1459
            FormatStyle(3)  =   "frmEMSS332.frx":15B5
            FormatStyle(4)  =   "frmEMSS332.frx":1665
            FormatStyle(5)  =   "frmEMSS332.frx":1719
            FormatStyle(6)  =   "frmEMSS332.frx":17F1
            ImageCount      =   0
            PrinterProperties=   "frmEMSS332.frx":18A9
         End
         Begin MSMask.MaskEdBox mskCardID 
            Height          =   315
            Left            =   1200
            TabIndex        =   17
            Top             =   3450
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdEditEng 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   5010
            TabIndex        =   22
            Top             =   3420
            Width           =   1245
         End
         Begin VB.CommandButton cmdCancelEng 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   5010
            TabIndex        =   25
            Top             =   3420
            Width           =   1245
         End
         Begin VB.CommandButton cmdAddEng 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   5010
            TabIndex        =   21
            Top             =   3060
            Width           =   1245
         End
         Begin VB.CommandButton cmdDelEng 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   5010
            TabIndex        =   23
            Top             =   3780
            Width           =   1245
         End
         Begin VB.CommandButton cmdOKEng 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   5010
            TabIndex        =   24
            Top             =   3060
            Width           =   1245
         End
         Begin EMS.ComboSelect cboName 
            Height          =   315
            Left            =   1200
            TabIndex        =   16
            Top             =   3030
            Width           =   2835
            _ExtentX        =   5001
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
         Begin VB.Label lblEngName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ-นามสกุล"
            Height          =   195
            Left            =   330
            TabIndex        =   86
            Top             =   3090
            Width           =   825
         End
         Begin VB.Label lblEngHour 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ทำงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   645
            TabIndex        =   85
            Top             =   3870
            Width           =   450
         End
         Begin VB.Label lblEngPersonalID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประจำตัว"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   84
            Top             =   3510
            Width           =   915
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชม."
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1800
            TabIndex        =   83
            Top             =   3870
            Width           =   255
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "นาที"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2895
            TabIndex        =   82
            Top             =   3870
            Width           =   300
         End
      End
      Begin VB.Frame fraEng_Y 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ตรวจสอบและลงนาม"
         Height          =   1875
         Left            =   6480
         TabIndex        =   30
         Top             =   2590
         Visible         =   0   'False
         Width           =   5055
         Begin VB.CommandButton cmdDate_Y 
            Height          =   315
            Left            =   3200
            Style           =   1  'Graphical
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   1220
            Width           =   365
         End
         Begin MSMask.MaskEdBox mskDate_Y 
            Height          =   315
            Left            =   2010
            TabIndex        =   33
            Top             =   1220
            Width           =   1160
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboCheckName1_Y 
            Height          =   315
            Left            =   2010
            TabIndex        =   94
            Top             =   450
            Width           =   2760
            _ExtentX        =   4868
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
         Begin EMS.ComboSelect cboCheckName2_Y 
            Height          =   315
            Left            =   2010
            TabIndex        =   95
            Top             =   840
            Width           =   2760
            _ExtentX        =   4868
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   1620
            TabIndex        =   74
            Top             =   1280
            Width           =   315
         End
         Begin VB.Label lblMan5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผอ.ขท./ช่างผู้ควบคุม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   510
            TabIndex        =   60
            Top             =   510
            Width           =   1425
         End
         Begin VB.Label lblMan6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "PS/FDR"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1320
            TabIndex        =   59
            Top             =   900
            Width           =   615
         End
      End
      Begin VB.Frame fraEng_N 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อุปสรรค"
         Height          =   1875
         Left            =   6480
         TabIndex        =   79
         Top             =   2590
         Visible         =   0   'False
         Width           =   5055
         Begin VB.CommandButton cmdDate_N 
            Height          =   300
            Left            =   3510
            Style           =   1  'Graphical
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   1320
            Width           =   300
         End
         Begin EMS.SmartTextBox txtObstacle 
            Height          =   495
            Left            =   660
            TabIndex        =   40
            Top             =   420
            Width           =   4275
            _ExtentX        =   7541
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin MSMask.MaskEdBox mskDate_N 
            Height          =   300
            Left            =   2190
            TabIndex        =   41
            Top             =   1320
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboCheckName_N 
            Height          =   315
            Left            =   2190
            TabIndex        =   96
            Top             =   930
            Width           =   2760
            _ExtentX        =   4868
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
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ชขท./ช่างผู้ควบคุม"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   690
            TabIndex        =   81
            Top             =   960
            Width           =   1455
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   2
            Left            =   1530
            TabIndex        =   80
            Top             =   1320
            Width           =   615
         End
      End
   End
   Begin VB.Frame fraEquip 
      BackColor       =   &H00E8EFE0&
      Height          =   4575
      Left            =   60
      TabIndex        =   47
      Top             =   1500
      Width           =   11650
      Begin VB.CheckBox chkEquip 
         Caption         =   "Check3"
         Height          =   195
         Left            =   535
         TabIndex        =   75
         Top             =   270
         Width           =   195
      End
      Begin GridEX20.GridEX grdDataEquip 
         Height          =   3285
         Left            =   120
         TabIndex        =   6
         Top             =   210
         Width           =   11385
         _ExtentX        =   20082
         _ExtentY        =   5794
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MultiSelect     =   -1  'True
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS332.frx":1A81
         Column(2)       =   "frmEMSS332.frx":1B8D
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS332.frx":1CC5
         FormatStyle(2)  =   "frmEMSS332.frx":1DA5
         FormatStyle(3)  =   "frmEMSS332.frx":1F01
         FormatStyle(4)  =   "frmEMSS332.frx":1FB1
         FormatStyle(5)  =   "frmEMSS332.frx":2065
         FormatStyle(6)  =   "frmEMSS332.frx":213D
         ImageCount      =   0
         PrinterProperties=   "frmEMSS332.frx":21F5
      End
      Begin EMS.SmartTextBox txtRemarkEquip 
         Height          =   735
         Left            =   600
         TabIndex        =   7
         Top             =   3720
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "บริการเพิ่มเติม"
         Height          =   255
         Left            =   120
         TabIndex        =   78
         Top             =   3540
         Width           =   1095
      End
   End
   Begin VB.Frame fraTool 
      BackColor       =   &H00E8EFE0&
      Height          =   4575
      Left            =   60
      TabIndex        =   48
      Top             =   1500
      Width           =   11650
      Begin VB.CheckBox chkTool 
         Caption         =   "Check3"
         Height          =   195
         Left            =   535
         TabIndex        =   76
         Top             =   240
         Width           =   195
      End
      Begin GridEX20.GridEX grdDataTool 
         Height          =   3285
         Left            =   120
         TabIndex        =   8
         Top             =   180
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   5794
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MultiSelect     =   -1  'True
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS332.frx":23CD
         Column(2)       =   "frmEMSS332.frx":24D9
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS332.frx":2609
         FormatStyle(2)  =   "frmEMSS332.frx":26E9
         FormatStyle(3)  =   "frmEMSS332.frx":2845
         FormatStyle(4)  =   "frmEMSS332.frx":28F5
         FormatStyle(5)  =   "frmEMSS332.frx":29A9
         FormatStyle(6)  =   "frmEMSS332.frx":2A81
         ImageCount      =   0
         PrinterProperties=   "frmEMSS332.frx":2B39
      End
      Begin EMS.SmartTextBox txtRemarkTool 
         Height          =   735
         Left            =   600
         TabIndex        =   9
         Top             =   3720
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "บริการเพิ่มเติม"
         Height          =   255
         Left            =   120
         TabIndex        =   77
         Top             =   3540
         Width           =   1095
      End
   End
   Begin VB.Frame fraHead 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1095
      Left            =   0
      TabIndex        =   61
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2400
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   390
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Left            =   11010
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   750
         Width           =   345
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   9840
         TabIndex        =   62
         TabStop         =   0   'False
         Top             =   30
         Width           =   1720
         _ExtentX        =   3043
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
      Begin EMS.SmartTextBox txtMeterActual 
         Height          =   315
         Left            =   7020
         TabIndex        =   2
         Top             =   390
         Width           =   1300
         _ExtentX        =   2302
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   7
         MaxValue        =   999999999
         MaxLength       =   9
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
      Begin EMS.SmartTextBox txtServiceCode 
         Height          =   315
         Left            =   4140
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   30
         Width           =   495
         _ExtentX        =   873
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
      Begin EMS.SmartTextBox txtMeterDefine 
         Height          =   315
         Left            =   9840
         TabIndex        =   64
         TabStop         =   0   'False
         Top             =   390
         Width           =   1720
         _ExtentX        =   3043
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2790
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   390
         Width           =   3460
         _ExtentX        =   6112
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   9840
         TabIndex        =   3
         Top             =   750
         Width           =   1160
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineNo 
         Height          =   315
         Left            =   1710
         TabIndex        =   73
         Top             =   30
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14936298
         Enabled         =   0   'False
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1710
         TabIndex        =   0
         Top             =   390
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMeterActualT 
         Height          =   315
         Left            =   7020
         TabIndex        =   88
         TabStop         =   0   'False
         Top             =   30
         Width           =   1300
         _ExtentX        =   2302
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   9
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
      Begin EMS.ComboSelect cboDriverName 
         Height          =   315
         Left            =   7020
         TabIndex        =   92
         Top             =   750
         Width           =   2250
         _ExtentX        =   3969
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
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ขับ/ควบคุม"
         Height          =   195
         Left            =   6020
         TabIndex        =   90
         Top             =   810
         Width           =   945
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "มิเตอร์สะสม"
         Height          =   195
         Left            =   6140
         TabIndex        =   89
         Top             =   90
         Width           =   825
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานที่"
         Height          =   195
         Left            =   1170
         TabIndex        =   72
         Top             =   450
         Width           =   495
      End
      Begin VB.Label lblMeter 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "มิเตอร์"
         Height          =   195
         Left            =   6500
         TabIndex        =   71
         Top             =   450
         Width           =   465
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดบริการ"
         Height          =   195
         Left            =   8820
         TabIndex        =   70
         Top             =   450
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสบริการ"
         Height          =   195
         Left            =   3345
         TabIndex        =   69
         Top             =   90
         Width           =   750
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   105
         TabIndex        =   68
         Top             =   90
         Width           =   1560
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงพ.6-08 เลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8505
         TabIndex        =   67
         Top             =   90
         Width           =   1290
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   9480
         TabIndex        =   66
         Top             =   810
         Width           =   315
      End
   End
   Begin EMS_Control.SmartTab SmartTab1 
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   1110
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   661
      CaptionColor    =   4210752
      BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      DisableCaptionColor=   14737632
      FocusLineColor  =   0
      MenuStyle       =   0
      FixWidth        =   0   'False
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   315
      Left            =   1260
      TabIndex        =   36
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   315
      Left            =   2400
      TabIndex        =   37
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   315
      Left            =   3540
      TabIndex        =   38
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   315
      Left            =   4680
      TabIndex        =   39
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9685
      TabIndex        =   50
      TabStop         =   0   'False
      Top             =   6180
      Width           =   2000
      _ExtentX        =   3519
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
      Left            =   6540
      TabIndex        =   51
      TabStop         =   0   'False
      Top             =   6180
      Width           =   2000
      _ExtentX        =   3519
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
      Left            =   3580
      TabIndex        =   52
      TabStop         =   0   'False
      Top             =   6180
      Width           =   2000
      _ExtentX        =   3519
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
      Left            =   660
      TabIndex        =   53
      TabStop         =   0   'False
      Top             =   6180
      Width           =   2000
      _ExtentX        =   3519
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
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   315
      Left            =   10440
      TabIndex        =   45
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   315
      Left            =   120
      TabIndex        =   35
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   315
      Left            =   9300
      TabIndex        =   43
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   315
      Left            =   10440
      TabIndex        =   44
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   195
      Left            =   120
      TabIndex        =   57
      Top             =   6240
      Width           =   435
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   195
      Index           =   0
      Left            =   2820
      TabIndex        =   56
      Top             =   6240
      Width           =   645
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   195
      Left            =   8700
      TabIndex        =   55
      Top             =   6240
      Width           =   885
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   195
      Left            =   5760
      TabIndex        =   54
      Top             =   6240
      Width           =   675
   End
End
Attribute VB_Name = "frmEMSS332"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'--- History ----------------------------
' Version 0.0.30 (08/06/2547)
'        1. GetServiceTable (Moccatong)
'                 - FLAG_OBSTACLE
'        2. InsertServiceTable (Moccatong)
'                 - FLAG_OBSTACLE
'        3. UpdateServiceTable (Moccatong)
'                 - FLAG_OBSTACLE
'
'
'
'----------------------------------------

Option Explicit

Private Const COLOR_BLUE = &HFF0000
Private Const COLOR_BLACK = &H0

Private Const DETAIL_TYPE_EQUIPMENT = "เครื่องจักรกล"
Private Const DETAIL_TYPE_TOOL = "อุปกรณ์ติดรถ"
Private Const DETAIL_TYPE_EQUIPMENT_FLAG = "E"
Private Const DETAIL_TYPE_TOOL_FLAG = "T"


'***********************************************
Private Const CONST_PART_COUNT = 8
Private Const CONST_PART_ORDER = 0
Private Const CONST_PDOC_NO = 1
Private Const CONST_MAKE_CODE = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PART_TYPE_CODE = 5
Private Const CONST_UNIT_NAME = 6
Private Const CONST_QUANTITY = 7

Private mCGridExPart As CGridEX
Private mCArrayPart As CGrdArray

Private mRecordCountPart As Long
'***********************************************

'***********************************************
Private Const CONST_EQ_COUNT = 3

Private Const CONST_EQ_SELECT = 0
Private Const CONST_EQ_DESC = 1
Private Const CONST_EQ_ID = 2

Private mCGridExEquip As CGridEX
Private mCArrayEquip As CGrdArray

Private mCheckClickEquip As Boolean
Private mNotCheckEquip As Boolean
'***********************************************

'***********************************************
Private Const CONST_TOOL_COUNT = 3

Private Const CONST_TOOL_SELECT = 0
Private Const CONST_TOOL_DESC = 1
Private Const CONST_TOOL_ID = 2

Private mCGridExTool As CGridEX
Private mCArrayTool As CGrdArray

Private mLoadReady As Boolean
Private mCheckClickTool As Boolean
Private mNotCheckTool As Boolean
'***********************************************

'***********************************************
Private Const CONST_ENG_COUNT = 7
Private Const CONST_ENG_ORDER = 0
Private Const CONST_CARD_ID = 1
Private Const CONST_FIRSTLAST_NAME = 2
Private Const CONST_HOUR = 3

Private Const CONST_FIRST_NAME = 4
Private Const CONST_LAST_NAME = 5
Private Const CONST_ENGINEER_ID = 6

Private mCGridExEng As CGridEX
Private mCArrayEng As CGrdArray

Private mEngineerID As String
Private mFirstName As String
Private mLastName As String

Private mModeEng As Enum_ScrMode
'***********************************************

Private mDisabledAllCommand As Boolean
Private mGetDataOnload As Boolean
Private mDohNo As String
Private mDocNO As String
Private mServiceTableID As String
Private mServiceOrderDetailID As String
Private mDohID As String
Private mMeterDefineD As String
Private mMeterDefineT As String
Private mMeterActualD As String
Private mMeterActualT As String
Private mModelCode As String
Private mDocSTATUS As String
Private mFlagObstacle As Boolean
Private mRequestName As String
Private mRequestPosition As String
Private mApproveName As String
Private mApprovePosition As String

Private mOrgId As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String

Private mFrom331 As Boolean
Private mRefresh As Boolean
Private mNotCheckFlagForE4 As Boolean
Private mMode As Enum_ScrMode
Private mP608Date As String
Private mWarning As Boolean
Private bFromMenu As Boolean

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS332"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ตารางการบำรุงรักษาและบริการหล่อลื่น"

Public Property Let SetIsWarning(pData As Boolean)
   mWarning = pData
End Property

Public Property Let SetFromMenu(pData As Boolean)
   bFromMenu = pData
End Property

Public Property Let ServiceTableID(pServiceTableID As String)
   mServiceTableID = pServiceTableID
End Property

Public Property Let ServiceOrderDetailID(pServiceOrderDetailID As String)
   mServiceOrderDetailID = pServiceOrderDetailID
End Property

Public Property Let DohNo(pDohno As String)
   mDohNo = pDohno
End Property

Public Property Let DocNo(pDocNo As String)
   mDocNO = pDocNo
End Property

Public Property Let Mode(pMode As String)
   mMode = pMode
End Property

Public Property Let GetDataOnload(pBln As Boolean)
   mGetDataOnload = pBln
End Property

Public Property Let bRefresh(pBln As Boolean)
   mRefresh = pBln
End Property

Public Property Let From331(pBln As Boolean)
   mFrom331 = pBln
End Property

Public Property Let DisabledAllCommand(pBln As Boolean)
   mDisabledAllCommand = pBln
End Property

Private Sub chkDocStatus_Click()
On Error GoTo ErrHandle

   If chkDocStatus.value = 1 Then
      optEng_Y.Visible = True
      optEng_N.Visible = True
      optEng_Y.value = True
      
      lblDate(1).Visible = True
      mskDate_Y.Visible = True
      cmdDate_Y.Visible = True
      
      If optEng_Y.value Then
         fraEng_Y.Visible = True
         fraEng_N.Visible = False
      Else
         fraEng_Y.Visible = False
         fraEng_N.Visible = True
      End If
      If Left$(Trim$(txtServiceCode.Text), 1) = "2" Then
         lblMeter.ForeColor = COLOR_BLACK
      Else
         If optEng_Y.value Then
            lblMeter.ForeColor = COLOR_BLUE
         Else
            lblMeter.ForeColor = COLOR_BLACK
         End If
      End If
      lblMan4.ForeColor = COLOR_BLUE
      If optEng_Y.value Then
         fraEng1.ForeColor = COLOR_BLUE
         lblEngHour.ForeColor = COLOR_BLUE
         lblEngName.ForeColor = COLOR_BLUE
         lblEngPersonalID.ForeColor = COLOR_BLUE
         
         lblMan5.ForeColor = COLOR_BLUE
         lblMan6.ForeColor = COLOR_BLUE
         lblDate(1).ForeColor = COLOR_BLUE
      Else
         fraEng1.ForeColor = COLOR_BLACK
         lblEngHour.ForeColor = COLOR_BLACK
         lblEngName.ForeColor = COLOR_BLACK
         lblEngPersonalID.ForeColor = COLOR_BLACK
         
         lblMan5.ForeColor = COLOR_BLACK
         lblMan6.ForeColor = COLOR_BLACK
         lblDate(1).ForeColor = COLOR_BLACK
      End If
   Else
      optEng_Y.Visible = False
      optEng_N.Visible = False
      
      fraEng_N.Visible = False
      lblMan4.ForeColor = COLOR_BLACK
      lblMeter.ForeColor = COLOR_BLACK
      fraEng1.ForeColor = COLOR_BLACK
      lblEngHour.ForeColor = COLOR_BLACK
      lblEngName.ForeColor = COLOR_BLACK
      lblEngPersonalID.ForeColor = COLOR_BLACK
      
      lblMan5.ForeColor = COLOR_BLACK
      lblMan6.ForeColor = COLOR_BLACK
      lblDate(1).ForeColor = COLOR_BLACK
      
      fraEng_Y.Visible = True
      lblDate(1).Visible = False
      mskDate_Y.Visible = False
      cmdDate_Y.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkEquip_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngValue As Long

   If Not mNotCheckEquip Then
      lngValue = chkEquip.value
      For i = 1 To mCArrayEquip.ItemCount
         mCArrayEquip.data(grdDataEquip.RowIndex(i), CONST_EQ_SELECT) = CStr(lngValue)
         Call mCGridExEquip.RefreshRowIndex(grdDataEquip.RowIndex(i))
      Next i
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkFlagForE4_Click()
On Error GoTo ErrHandle

   If chkFlagForE4.value = 0 Then
      GoTo BEFORE_EXIT
   End If

   If mNotCheckFlagForE4 Then
      mNotCheckFlagForE4 = False
      GoTo BEFORE_EXIT
   End If

   If Len(txtRemark.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ข้อเสนอแนะ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtRemark.Enabled Then
         txtRemark.SetFocus
      End If
      chkFlagForE4.value = 0
      GoTo BEFORE_EXIT
   End If
   If Len(cboServiceBossName.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "หัวหน้าหน่วยบริการหล่อลื่น"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboServiceBossName.Enabled Then
         cboServiceBossName.SetFocus
      End If
      chkFlagForE4.value = 0
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagForE4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkTool_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngValue As Long

   If Not mNotCheckTool Then
      lngValue = chkTool.value
      For i = 1 To mCArrayTool.ItemCount
         mCArrayTool.data(grdDataTool.RowIndex(i), CONST_TOOL_SELECT) = lngValue
         Call mCGridExTool.RefreshRowIndex(grdDataTool.RowIndex(i))
      Next i
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkTool_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddEng_Click()
On Error GoTo ErrHandle

   mModeEng = Add
   Call SetModeEng

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddEng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelEng_Click()
On Error GoTo ErrHandle

   Call FillDataEng
   If mCArrayEng.ItemCount > 0 Then
      mModeEng = Ready
   Else
      mModeEng = Initial
   End If
   Call SetLocalMode(True)
   Call SetModeEng

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelEng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCardID_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS_305
   Dim strID As String
   Dim strName As String
   Dim strSName As String
   Dim strCardID As String
   Dim blnSelect As Boolean
   
   Set frm = New frmEMSS_305
   frm.SetServiceOption = "1"
   frm.show vbModal
      blnSelect = frm.gSelect
      strID = frm.EngineerID
      strName = frm.FIRSTNAME
      strSName = frm.LASTNAME
      strCardID = frm.CardID
   Unload frm
   
   If blnSelect Then
      cboName.Text = strName & " " & strSName
      mskCardID.Text = strCardID
      mEngineerID = strID
      mFirstName = strName
      mLastName = strSName
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCardID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_N_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_N)
   Me.Enabled = True
   If mskDate_N.Enabled Then
      mskDate_N.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_N_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Y_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Y)
   Me.Enabled = True
   If mskDate_Y.Enabled Then
      mskDate_Y.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Y_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelEng_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not MsgBox(GetMsg(Delete_Data_Confirm, "ผู้ซ่อม"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   Call RemoveEngineer
   'Call RefreshNoEng
   
   Call FillDataEng
   If mCArrayEng.ItemCount > 0 Then
      mModeEng = Ready
   Else
      mModeEng = Initial
   End If
   Call SetModeEng

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelEng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not MsgBox(GetMsg(Delete_Data_Confirm, "การบำรุงรักษาและบริการหล่อลื่น"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteServiceTable Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = ""
   mP608Date = ""
   mMode = Initial
   Call SetLocalMode
   mModeEng = Initial
   Call SetModeEng
   
   mCArrayEquip.Clear
   mCGridExEquip.Rebind
   grdDataEquip.ColumnAutoResize = True
   mCArrayTool.Clear
   mCGridExTool.Rebind
   grdDataTool.ColumnAutoResize = True
   mCArrayPart.Clear
   mCGridExPart.Rebind
   grdDataPart.ColumnAutoResize = True
   mCArrayEng.Clear
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True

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

Private Function DeleteServiceTable() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeleteServiceTable = False
   
   strServiceName = "E3_DelServiceTable"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mServiceTableID) Then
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
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteServiceTable = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteServiceTable")
   err.Raise gErrhandler.LastErrNo, "DeleteServiceTable", gErrhandler.LastErrMsg
End Function

Private Sub cmdEditEng_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateEngineer Then
      GoTo BEFORE_EXIT
   End If

   If Len(cboName.Text) = 0 Then
      If Not GetEngineer Then
         Me.Enabled = True
         If mskCardID.Enabled Then
            mskCardID.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call EditEngineer

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditEng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOKEng_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim strID As String

   If mModeEng <> Add Then
      GoTo BEFORE_EXIT
   End If

   If Not ValidateEngineer Then
      GoTo BEFORE_EXIT
   End If

   If Len(cboName.Text) = 0 Then
      If Not GetEngineer Then
         Me.Enabled = True
         If mskCardID.Enabled Then
            mskCardID.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   strID = mEngineerID
   
   Call AddEngineer
   Call SetFocusGrid(strID)
   Call FillDataEng
   mModeEng = Add
   Call SetModeEng

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOKEng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SelectOrg

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectOrg()
On Error GoTo ErrHandle

   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.gService_Type = gUser.Org_Level
   frm.show vbModal
   If Not frm.SelectCancel Then
      mOrgCode = frm.gOrg_Code
      mOrgSubCode = frm.gORG_SUBCODE
      mOrgName = frm.gOrg_Name
      mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
      txtOrgName.Text = mOrgName
      mOrgId = frm.gOrg_ID
   End If
   Unload frm
      
   Me.Enabled = True
   If mskOrgCode.Enabled Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Sub

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF307
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
    
   Call clsReport.AddParam(mServiceTableID, "SERVICE_TABLE_ID")
         
   If Not clsReport.Prints(errcode) Then GoTo BEFORE_EXIT
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If


   Dim errcode As Long

   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmEMSS332s.Add = False
   If Not SelectServiceTableID Then
      GoTo BEFORE_EXIT
   End If
   
   mMode = Ready
   If mCArrayEng.ItemCount > 0 Then
      mModeEng = Ready
   Else
      mModeEng = Initial
   End If
   
   Call SetModeEng
   Call SetLocalMode
   Call FillDataPart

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

Private Sub cmdView104_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If grdDataPart.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   frmEMSS333.DohNo = mskMachineNo.Text
   frmEMSS333.P104 = mCArrayPart.data(grdDataPart.RowIndex(grdDataPart.row), CONST_PDOC_NO)
   frmEMSS333.P608 = txtDocNo.Text
   frmEMSS333.SetSystemCode = "E3"
   frmEMSS333.SetIsWarning = mWarning
   frmEMSS333.SetFromMenu = bFromMenu
   frmEMSS333.ServiceTableID = mServiceTableID
   Call Openform_Child(frmEMSS333, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload Me
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView104_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   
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

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmd104.tag = "ADD_PART_REQ"
   cmdView104.tag = "VIEW_PART_REQ"
   
   Call InitForm_Style(Me)
   Call SETUI
   Call InitGridEquip
   Call InitGridEng
   Call InitGridTool
   Call InitGridPart
   
   cboDriverName.Clone = gCboOfficer
   cboDriverName.LockLevel = cbsOffice
   
   cboServiceBossName.Clone = gCboOfficer
   cboServiceBossName.LockLevel = cbsOffice
   
   cboCheckName1_Y.Clone = gCboOfficer
   cboCheckName1_Y.LockLevel = cbsOffice
   
   cboCheckName2_Y.Clone = gCboOfficer
   cboCheckName2_Y.LockLevel = cbsOffice
   
   cboCheckName_N.Clone = gCboOfficer
   cboCheckName_N.LockLevel = cbsOffice
   
   cboName.Clone = gCboEngineer
   cboName.LockLevel = cbsFull
   
   mModeEng = Initial
   Call SetModeEng
   mMode = Initial
   Call SetLocalMode
   
   If mGetDataOnload Then
      
      If Not GetServiceTable Then
         GoTo BEFORE_EXIT
      End If
      
      mMode = Ready
      If mCArrayEng.ItemCount > 0 Then
         mModeEng = Ready
      Else
         mModeEng = Initial
      End If
      
      Call SetModeEng
      Call SetLocalMode
      Call FillDataPart
      Call FillDataEng
      
   End If
   
BEFORE_EXIT:
   mLoadReady = True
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

   Dim lngTop As Long
   Dim lngLeft As Long

   lngTop = fraEquip.Top
   lngLeft = fraEquip.Left
   
   fraTool.Top = lngTop
   fraTool.Left = lngLeft
   fraPart.Top = lngTop
   fraPart.Left = lngLeft
   fraEng.Top = lngTop
   fraEng.Left = lngLeft

   SmartTab1.AddMenu ("รายการตรวจสอบส่วนเครื่องจักรกล")
   SmartTab1.AddMenu ("รายการตรวจสอบส่วนอุปกรณ์ติดรถ")
   SmartTab1.AddMenu ("ใบเบิกอะไหล่")
   SmartTab1.AddMenu ("บันทึกปิดงาน")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineNo.Mask = gConstMachineMask8
   Else
      mskMachineNo.Mask = gConstMachineMask9
   End If
   
   mskOrgCode.Mask = gConstOrgAddressMask
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME
   mOrgId = gUser.ORG_ID
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Y.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_N.Picture = LoadResPicture("CALENDAR", 0)
   
   
'*************************************************************

   mskCardID.Mask = gConstCardIDMask
   cboMin.Clear
   cboMin.AddItem "0"
   cboMin.AddItem "30"
   cboMin.listindex = 0

'*************************************************************

   chkDocStatus.value = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmd104_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If chkDocStatus.value = 1 Then
      MsgBox "ไม่สามารถจัดทำใบเบิก-จ่ายอะไหล่ เนื่องจากตารางบริการปิดแล้ว", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If GetLastName Then
      frmEMSS333.RequestName = mRequestName
      frmEMSS333.RequestPosition = mRequestPosition
      frmEMSS333.ApproveName = mApproveName
      frmEMSS333.ApprovePosition = mApprovePosition
   End If
   
   frmEMSS333.P608 = txtDocNo.Text
   frmEMSS333.DohNo = mskMachineNo.Text
   If chk104.value = 1 Then
      frmEMSS333.bGetModelDetail = True
      frmEMSS333.ServiceCode = txtServiceCode.Text
      frmEMSS333.ModelCode = mModelCode
   End If
   frmEMSS333.SetSystemCode = "E3"
   frmEMSS333.SetIsWarning = mWarning
   frmEMSS333.SetFromMenu = bFromMenu
   frmEMSS333.ServiceTableID = mServiceTableID
   Call Openform_Child(frmEMSS333, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload Me
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd104_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   mMode = Add
   Call SetLocalMode
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   mOrgId = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   
   frmEMSS332s.Add = True
   If Not SelectServiceTableID Then
      mModeEng = Initial
      Call SetModeEng
      mMode = Initial
      Call SetLocalMode
      GoTo BEFORE_EXIT
   End If
   mModeEng = Initial
   Call SetModeEng
   mCArrayEng.Clear
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True
   mCArrayPart.Clear
   mCGridExPart.Rebind
   grdDataPart.ColumnAutoResize = True
   Call FillDataPart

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mMode = Add Then
      txtDocNo.Text = ""
      mP608Date = ""
      mMode = Initial
      mModeEng = Initial
   Else
      If Not GetServiceTable Then
         mMode = Initial
         mModeEng = Initial
      Else
         mMode = Ready
         If mCArrayEng.ItemCount > 0 Then
            mModeEng = Ready
         Else
            mModeEng = Initial
         End If
      End If
   End If
   
   Call SetModeEng
   Call SetLocalMode
   Call FillDataPart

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If mCArrayEng.ItemCount > 0 Then
      mModeEng = Ready
   Else
      mModeEng = Initial
   End If
   Call SetModeEng
   mMode = Edit
   Call SetLocalMode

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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mFrom331 Then
      Call frmEMSS331.GetServiceOrder
      Call frmEMSS331.RefreshMode
   ElseIf mWarning = True Then
      frmEMSS400.pFromMenu = bFromMenu
      Call Openform_Child(frmEMSS400)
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateHeadData Then
      GoTo BEFORE_EXIT
   End If

   If Not UpdatePlanEquipMeter Then
      GoTo BEFORE_EXIT
   End If
   
   If mMode = Add Then
      If Not InsertServiceTable Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mMode = Edit Then
      If Not UpdateServiceTable Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetServiceTable Then
      GoTo BEFORE_EXIT
   End If
   
   mMode = Ready
   Call SetLocalMode
   Call FillDataPart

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS332 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataEng_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If mLoadReady Then
      Call FillDataEng
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdDataEng_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataEquip_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim i As Long
   Dim blnHaveSelect As Boolean
   Dim lngValue As Long

   If grdDataEquip.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not mCheckClickEquip Then
      GoTo BEFORE_EXIT
   End If
   
   If mMode <> Add And mMode <> Edit Then
      GoTo BEFORE_EXIT
   End If
   
   lngValue = Val(mCArrayEquip.data(grdDataEquip.RowIndex(grdDataEquip.row), CONST_EQ_SELECT))
   lngValue = (lngValue + 1) Mod 2
   mCArrayEquip.data(grdDataEquip.RowIndex(grdDataEquip.row), CONST_EQ_SELECT) = CStr(lngValue)
   Call mCGridExEquip.RefreshRowIndex(grdDataEquip.RowIndex(grdDataEquip.row))
   
   If lngValue = 0 Then
      mNotCheckEquip = True
      chkEquip.value = 0
      mNotCheckEquip = False
   Else
      For i = 1 To mCArrayEquip.ItemCount
         If Val(mCArrayEquip.data(grdDataEquip.RowIndex(i), CONST_EQ_SELECT)) = 0 Then
            blnHaveSelect = False
            Exit For
         End If
         blnHaveSelect = True
      Next i
         If blnHaveSelect Then
            mNotCheckEquip = True
            chkEquip.value = 1
            mNotCheckEquip = False
         End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdDataEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataEquip_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle

   mCheckClickEquip = False
   
   If grdDataEquip.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If grdDataEquip.HitTest(X, Y) <> jgexHTCell Then
      GoTo BEFORE_EXIT
   End If
   If grdDataEquip.ColFromPoint(X, Y).Index <> CONST_EQ_SELECT + 1 Then
      GoTo BEFORE_EXIT
   End If
   
   mCheckClickEquip = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdDataEquip_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataPart_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillDataPart

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdDataPart_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDataPart()
On Error GoTo ErrHandle

   If grdDataPart.row <= 0 Then
      cmdView104.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   If Len(mCArrayPart.data(grdDataPart.RowIndex(grdDataPart.row), CONST_PDOC_NO)) > 0 Then
      cmdView104.Enabled = cBoolTag(cmdView104.tag) And Not mDisabledAllCommand
   Else
      cmdView104.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataPart")
   err.Raise gErrhandler.LastErrNo, "FillDataPart", gErrhandler.LastErrMsg
End Sub

Private Sub grdDataTool_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim i As Long
   Dim blnHaveSelect As Boolean
   Dim lngValue As Long

   If grdDataTool.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not mCheckClickTool Then
      GoTo BEFORE_EXIT
   End If
   
   If mMode <> Add And mMode <> Edit Then
      GoTo BEFORE_EXIT
   End If
   
   lngValue = Val(mCArrayTool.data(grdDataTool.RowIndex(grdDataTool.row), CONST_TOOL_SELECT))
   lngValue = (lngValue + 1) Mod 2
   mCArrayTool.data(grdDataTool.RowIndex(grdDataTool.row), CONST_TOOL_SELECT) = lngValue
   Call mCGridExTool.RefreshRowIndex(grdDataTool.RowIndex(grdDataTool.row))
   
   If lngValue = 0 Then
      mNotCheckTool = True
      chkTool.value = 0
  Else
      For i = 1 To mCArrayTool.ItemCount
         If Val(mCArrayTool.data(grdDataTool.RowIndex(i), CONST_TOOL_SELECT)) = 0 Then
            blnHaveSelect = False
            Exit For
         End If
         blnHaveSelect = True
      Next i
         If blnHaveSelect Then
            mNotCheckTool = True
            chkTool.value = 1
            mNotCheckTool = False
         End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdDataTool_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataTool_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   
   mCheckClickTool = False
   
   If grdDataTool.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If grdDataTool.HitTest(X, Y) <> jgexHTCell Then
      GoTo BEFORE_EXIT
   End If
   If grdDataTool.ColFromPoint(X, Y).Index <> CONST_TOOL_SELECT + 1 Then
      GoTo BEFORE_EXIT
   End If
   
   mCheckClickTool = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdDataTool_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_Change()
On Error GoTo ErrHandle
   
   mEngineerID = ""
'   cboName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskCardID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If

   If Not ValidateCardID Then
      GoTo BEFORE_EXIT
   End If

   If Not GetEngineer Then
      Me.Enabled = True
      If mskCardID.Enabled Then
         mskCardID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Me.Enabled = True
   Call SetHighLightMaskEdBox(mskCardID)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateCardID() As Boolean
On Error GoTo ErrHandle
   
   ValidateCardID = False
   
   If mskCardID.Text = gConstCardIDFormat Then
      MsgBox GetMsg(Missing_Data, "รหัสประจำตัว"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskCardID.Enabled Then
         mskCardID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If InStr(mskCardID.Text, "_") > 0 Then
      MsgBox GetMsg(Invalid_Data, "รหัสประจำตัว"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskCardID.Enabled Then
         mskCardID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateCardID = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCardID")
   err.Raise gErrhandler.LastErrNo, "ValidateCardID", gErrhandler.LastErrMsg
End Function

Private Function ValidateEngineer() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim strCardID As String

   ValidateEngineer = False

   If Not ValidateCardID Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtHour.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชั่วโมงทำงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtHour.Enabled Then
         txtHour.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(txtHour.Text) Then
      MsgBox GetMsg(Invalid_Data, "ชั่วโมงทำงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtHour.Enabled Then
         txtHour.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Val(txtHour.Text) = 0 And cboMin.List(cboMin.listindex) = "0" Then
      MsgBox GetMsg(Missing_Data, "ชั่วโมงทำงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtHour.Enabled Then
         txtHour.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   strCardID = mskCardID.Text
   
   If mModeEng <> Add Then
      If strCardID = mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_CARD_ID) Then
         ValidateEngineer = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   For i = 1 To mCArrayEng.ItemCount
      If strCardID = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_CARD_ID) Then
         MsgBox GetMsg(Duplicate_Data, "รหัสประจำตัวผู้ซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskCardID.Enabled Then
            mskCardID.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i

   ValidateEngineer = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEngineer")
   err.Raise gErrhandler.LastErrNo, "ValidateEngineer", gErrhandler.LastErrMsg
End Function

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

Private Sub mskDate_N_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_N)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_N_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Y_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_Y)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Y_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   mOrgId = ""
   txtOrgName.Text = ""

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

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   If Not ValidateOrgCode Then
      GoTo BEFORE_EXIT
   End If
   If Not GetOrgCode Then
      GoTo BEFORE_EXIT
   End If
   Me.Enabled = True
   If mskOrgCode.Enabled Then
      Call SetHighLightMaskEdBox(mskOrgCode)
   End If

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

Private Function ReplaceOrg(pString As String) As String
On Error GoTo ErrHandle

   ReplaceOrg = Replace(Format_OrgAddress(pString, False), "_", "")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function ValidateOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   ValidateOrgCode = False
   
   If mskOrgCode.Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "รหัสหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode.Enabled Then mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      strOrg = ReplaceMask(mskOrgCode.Text)
      If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
         MsgBox GetMsg(Invalid_Data, "รหัสหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

Private Function GetOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim str As String

   GetOrgCode = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   str = ReplaceOrg(mskOrgCode.Text)
   strOrgCode = Left$(str, 3)
   If Len(str) = 5 Then
      strOrgSubCode = Right$(str, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode.Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mOrgId = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtOrgName.Text = strData
   
   GetOrgCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgCode")
   err.Raise gErrhandler.LastErrNo, "GetOrgCode", gErrhandler.LastErrMsg
End Function

Private Sub optEng_N_Click()
On Error GoTo ErrHandle

   fraEng_Y.Visible = False
   fraEng_N.Visible = True
   
   lblDate(2).Visible = True
   mskDate_N.Visible = True
   cmdDate_N.Visible = True
   
   If optEng_N Then
      lblMeter.ForeColor = COLOR_BLACK
      fraEng1.ForeColor = COLOR_BLACK
      lblEngHour.ForeColor = COLOR_BLACK
      lblEngName.ForeColor = COLOR_BLACK
      lblEngPersonalID.ForeColor = COLOR_BLACK
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optEng_N_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optEng_Y_Click()
On Error GoTo ErrHandle

   fraEng_Y.Visible = True
   fraEng_N.Visible = False
   If optEng_Y.value Then
      lblMeter.ForeColor = COLOR_BLUE
      fraEng1.ForeColor = COLOR_BLUE
      lblEngHour.ForeColor = COLOR_BLUE
      lblEngName.ForeColor = COLOR_BLUE
      lblEngPersonalID.ForeColor = COLOR_BLUE
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optEng_Y_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(Index As Integer)
On Error GoTo ErrHandle

   If Index = 0 Then
       fraEquip.Visible = True
       fraTool.Visible = False
       fraPart.Visible = False
       fraEng.Visible = False
   ElseIf Index = 1 Then
       fraEquip.Visible = False
       fraTool.Visible = True
       fraPart.Visible = False
       fraEng.Visible = False
   ElseIf Index = 2 Then
       fraEquip.Visible = False
       fraTool.Visible = False
       fraPart.Visible = True
       fraEng.Visible = False
   ElseIf Index = 3 Then
       fraEquip.Visible = False
       fraTool.Visible = False
       fraPart.Visible = False
       fraEng.Visible = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectServiceTableID() As Boolean
On Error GoTo ErrHandle

   SelectServiceTableID = False

   Dim strID As String
   Dim strServiceOrderDetailID As String
   Dim strDocNo As String
   Dim strDocDate As String
   Dim strDohNo As String
   Dim blnSelect As Boolean
   
   frmEMSS332s.show vbModal
      blnSelect = frmEMSS332s.gSelect
      strID = frmEMSS332s.ServiceTableID
      strDocNo = frmEMSS332s.DocNo
      strDocDate = frmEMSS332s.P608Date
      strServiceOrderDetailID = frmEMSS332s.ServiceTalbleDetailID
      strDohNo = frmEMSS332s.DohNo
   Unload frmEMSS332s

   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If

   mServiceTableID = strID
   mServiceOrderDetailID = strServiceOrderDetailID
   mskMachineNo.Text = strDohNo
   txtDocNo.Text = strDocNo
   mP608Date = strDocDate
   
   If Not UpdatePlanEquipMeter Then
      GoTo BEFORE_EXIT
   End If
   If mMode = Add Then
      If Not GetServiceTable0 Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not GetServiceTable Then
         GoTo BEFORE_EXIT
      End If
   End If

   SelectServiceTableID = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectServiceTableID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   
   strNo = Format_Machine(mskMachineNo.Text, False)
      
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strNo) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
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

Public Function GetServiceTable() As Boolean
On Error GoTo ErrHandle

   GetServiceTable = False

   Dim i As Long
   Dim j As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim pDataEquip() As String
   Dim pDataTool() As String
   Dim pDataPart() As String
   Dim pDataEng() As String
   
   Dim lngCount As Long
   Dim strCheckName1 As String
   Dim strCheckDate As String
   Dim strDetailType As String
   Dim strServiceDesc As String
   Dim strServiceTableDetailID As String
   Dim strStatus As String
   Dim blnHaveEquipStatusNo As Boolean
   Dim blnHaveToolStatusNo As Boolean

   GetServiceTable = False
   
   strServiceName = "E3_GetServiceTable"
   
   Call ClearHeadText(False)
   Call ClearAllText
   mCArrayEquip.Clear
   mCGridExEquip.Rebind
   grdDataEquip.ColumnAutoResize = True
   mCArrayTool.Clear
   mCGridExTool.Rebind
   grdDataTool.ColumnAutoResize = True
   mCArrayPart.Clear
   mCGridExPart.Rebind
   grdDataPart.ColumnAutoResize = True
   mCArrayEng.Clear
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mServiceTableID) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, , True) Then GoTo BEFORE_EXIT
   
   ReDim pDataEquip(CONST_EQ_COUNT - 1) As String
   ReDim pDataTool(CONST_TOOL_COUNT - 1) As String
   ReDim pDataPart(CONST_PART_COUNT - 1) As String
   ReDim pDataEng(CONST_ENG_COUNT - 1) As String
   
   mServiceOrderDetailID = gSASc.SASDGetValue(lngSout, "SERVICE_ORDER_D_ID")
   mDohID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   mskMachineNo = Format_Machine(gSASc.SASDGetValue(lngSout, "DOH_NO"), True)
   
   mMeterDefineT = gSASc.SASDGetValue(lngSout, "METER_DEFINE")
   mMeterDefineD = gSASc.SASDGetValue(lngSout, "METER_DEFINE_D")
   txtMeterDefine.Text = FormatMeter(mMeterDefineT, mMeterDefineD)
   
   txtDocNo.Text = gSASc.SASDGetValue(lngSout, "DOC_NO")
   mP608Date = ThaiDate(SASDGetValue(gSASc, lngSout, "SERVICE_ORDER_DOC_DATE"))
   txtServiceCode.Text = gSASc.SASDGetValue(lngSout, "SERVICE_CODE")
   mModelCode = gSASc.SASDGetValue(lngSout, "MODEL_CODE")
   mskDate.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "DOC_DATE"), True)
   mskOrgCode.Text = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_OPERATE"), True)
   mOrgId = gSASc.SASDGetValue(lngSout, "ORG_ID_OPERATE")
   txtOrgName.Text = gSASc.SASDGetValue(lngSout, "ORG_NAME_OPERATE")
   
   mMeterActualT = gSASc.SASDGetValue(lngSout, "METER_ACTUAL_T")
   mMeterActualD = gSASc.SASDGetValue(lngSout, "METER_ACTUAL_D")
   txtMeterActualT.Text = mMeterActualT
   txtMeterActual.Text = mMeterActualD
   
   cboDriverName.TextStamp (gSASc.SASDGetValue(lngSout, "DRIVER_NAME"))
   txtRemark.Text = gSASc.SASDGetValue(lngSout, "REMARK")
   txtRemarkEquip.Text = gSASc.SASDGetValue(lngSout, "REMARK_EQ")
   txtRemarkTool.Text = gSASc.SASDGetValue(lngSout, "REMARK_TOOL")
   
   mNotCheckFlagForE4 = True
   chkFlagForE4.value = IIf(gSASc.SASDGetValue(lngSout, "FLAG_FOR_E4") = "Y", 1, 0)
   mNotCheckFlagForE4 = False
   cboServiceBossName.TextStamp (gSASc.SASDGetValue(lngSout, "SERVICE_BOSS_NAME"))
   If gSASc.SASDGetValue(lngSout, "DOC_STATUS") = gReqStatus.Close Then
      chkDocStatus.value = 1
   Else
      chkDocStatus.value = 0
   End If
   strCheckDate = UserDateToThai(gSASc.SASDGetValue(lngSout, "CHECK_DATETIME"))
   strCheckName1 = gSASc.SASDGetValue(lngSout, "CHECK_NAME1")
   cboCheckName1_Y.Text = strCheckName1
   cboCheckName_N.Text = strCheckName1
   cboCheckName2_Y.Text = gSASc.SASDGetValue(lngSout, "CHECK_NAME2")
   
   If chkDocStatus.value = 1 Then
      mskDate_Y.Text = strCheckDate
      mskDate_Y.Visible = True
      mskDate_N.Text = strCheckDate
      mskDate_N.Visible = True
      If gSASc.SASDGetValue(lngSout, "FLAG_OBSTACLE") = "N" Then '08/06/2547 >> FLAG_OBSTACLE = "N" หมายถึง ไม่มีอุปสรรค
         optEng_Y.value = True
         optEng_N.value = False
         mFlagObstacle = False
      Else
         optEng_Y.value = False
         optEng_N.value = True
         txtObstacle.Text = gSASc.SASDGetValue(lngSout, "OBSTACLE")
         mFlagObstacle = True
      End If
   Else
      fraEng_Y.Visible = True
      fraEng_N.Visible = False
   End If
   
   lngCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_N"))
   For i = 1 To lngCount
      
      lngRow = i - 1
         
      strDetailType = SASDGetValue_Array(gSASc, lngSout, "DETAIL_TYPE", lngRow)
      strServiceDesc = SASDGetValue_Array(gSASc, lngSout, "SERVICE_DESC", lngRow)
      strServiceTableDetailID = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_D_ID", lngRow)
      strStatus = SASDGetValue_Array(gSASc, lngSout, "STATUS", lngRow)
      
      If strDetailType = DETAIL_TYPE_EQUIPMENT_FLAG Then
      
         If strStatus = "Y" Then
            pDataEquip(CONST_EQ_SELECT) = "1"
         Else
            pDataEquip(CONST_EQ_SELECT) = "0"
            blnHaveEquipStatusNo = True
         End If
         pDataEquip(CONST_EQ_DESC) = strServiceDesc
         pDataEquip(CONST_EQ_ID) = strServiceTableDetailID
         If Not mCArrayEquip.Add(pDataEquip) Then
            GoTo BEFORE_EXIT
         End If
         mNotCheckEquip = True
         If blnHaveEquipStatusNo Then
            chkEquip.value = 0
         Else
            chkEquip.value = 1
         End If
         mNotCheckEquip = False
      
      Else
      
         If strStatus = "Y" Then
            pDataTool(CONST_TOOL_SELECT) = "1"
         Else
            pDataTool(CONST_TOOL_SELECT) = "0"
            blnHaveToolStatusNo = True
         End If
         pDataTool(CONST_TOOL_DESC) = strServiceDesc
         pDataTool(CONST_TOOL_ID) = strServiceTableDetailID
         If Not mCArrayTool.Add(pDataTool) Then
            GoTo BEFORE_EXIT
         End If
         mNotCheckTool = True
         If blnHaveToolStatusNo Then
            chkTool.value = 0
         Else
            chkTool.value = 1
         End If
         mNotCheckTool = False
      End If

   Next i
   
   lngCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_P"))
   For i = 1 To lngCount

      lngRow = i - 1
   
      pDataPart(CONST_PART_ORDER) = CStr(i)
      pDataPart(CONST_PDOC_NO) = SASDGetValue_Array(gSASc, lngSout, "PDOC_NO", lngRow)
      pDataPart(CONST_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE", lngRow)
      pDataPart(CONST_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE", lngRow)
      pDataPart(CONST_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", lngRow)
      pDataPart(CONST_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", lngRow)
      pDataPart(CONST_UNIT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", lngRow)
      pDataPart(CONST_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "QUANTITY", lngRow)

      If Not mCArrayPart.Add(pDataPart) Then
         GoTo BEFORE_EXIT
      End If

   Next i
   
   lngCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_M"))
   For i = 1 To lngCount

      lngRow = i - 1
      
      pDataEng(CONST_ENG_ORDER) = CStr(i)
      pDataEng(CONST_CARD_ID) = FormatMask(SASDGetValue_Array(gSASc, lngSout, "CARD_ID", lngRow), gConstCardIDMask)
      pDataEng(CONST_FIRST_NAME) = SASDGetValue_Array(gSASc, lngSout, "FIRSTNAME", lngRow)
      pDataEng(CONST_LAST_NAME) = SASDGetValue_Array(gSASc, lngSout, "LASTNAME", lngRow)
      pDataEng(CONST_FIRSTLAST_NAME) = pDataEng(CONST_FIRST_NAME) & " " & pDataEng(CONST_LAST_NAME)
      pDataEng(CONST_HOUR) = Format$(SASDGetValue_Array(gSASc, lngSout, "MAN_HOUR", lngRow), "0.0")
      pDataEng(CONST_ENGINEER_ID) = SASDGetValue_Array(gSASc, lngSout, "ENGINEER_ID", lngRow)

      If Not mCArrayEng.Add(pDataEng) Then
         GoTo BEFORE_EXIT
      End If

   Next i
   
   txtCreater.Text = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
   
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   
   mCGridExEquip.Rebind
   grdDataEquip.ColumnAutoResize = True
   mCGridExTool.Rebind
   grdDataTool.ColumnAutoResize = True
   mCGridExPart.Rebind
   grdDataPart.ColumnAutoResize = True
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True
   
   GetServiceTable = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceTable")
   err.Raise gErrhandler.LastErrNo, "GetServiceTable", gErrhandler.LastErrMsg
End Function

Private Function GetServiceTable0() As Boolean
On Error GoTo ErrHandle

   GetServiceTable0 = False

   Dim i As Long
   Dim j As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pDataEquip() As String
   Dim pDataTool() As String
   Dim lngCount As Long
   Dim strDetailType As String
   Dim strServiceDesc As String
   Dim strServiceTableDetailID As String
   
   GetServiceTable0 = False
   
   strServiceName = "E3_GetServiceTable0"
   
   mCArrayEquip.Clear
   mCGridExEquip.Rebind
   grdDataEquip.ColumnAutoResize = True
   mCArrayTool.Clear
   mCGridExTool.Rebind
   grdDataTool.ColumnAutoResize = True
   mCArrayPart.Clear
   mCGridExPart.Rebind
   grdDataPart.ColumnAutoResize = True
   mCArrayEng.Clear
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_ORDER_D_ID", mServiceOrderDetailID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, , True) Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim pDataEquip(CONST_EQ_COUNT - 1) As String
   ReDim pDataTool(CONST_TOOL_COUNT - 1) As String
   
   lngCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   
   mskMachineNo = Format_Machine(gSASc.SASDGetValue(lngSout, "DOH_NO"), True)
   mDohID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   
   mMeterDefineT = gSASc.SASDGetValue(lngSout, "METER_DEFINE")
   txtMeterDefine.Text = mMeterDefineT
   txtServiceCode.Text = gSASc.SASDGetValue(lngSout, "SERVICE_CODE")
   
   mskOrgCode.Text = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_OPERATE"), True)
   mOrgId = gSASc.SASDGetValue(lngSout, "ORG_ID")
   txtOrgName.Text = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   
   cboDriverName.TextStamp (gSASc.SASDGetValue(lngSout, "DRIVER_NAME"))
   cboServiceBossName.TextStamp (gSASc.SASDGetValue(lngSout, "SERVICE_BOSS_NAME"))
   cboCheckName1_Y.TextStamp (gSASc.SASDGetValue(lngSout, "CHECK_NAME1"))
   cboCheckName2_Y.TextStamp (gSASc.SASDGetValue(lngSout, "CHECK_NAME2"))
   cboCheckName_N.TextStamp (gSASc.SASDGetValue(lngSout, "CHECK_NAME1"))

   
   For i = 1 To lngCount
      
      lngRow = i - 1
         
      strDetailType = SASDGetValue_Array(gSASc, lngSout, "DETAIL_TYPE", lngRow)
      strServiceDesc = SASDGetValue_Array(gSASc, lngSout, "SERVICE_DESC", lngRow)
      strServiceTableDetailID = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_D_ID", lngRow)
      If strDetailType = DETAIL_TYPE_EQUIPMENT_FLAG Then
         pDataEquip(CONST_EQ_SELECT) = "0"
         pDataEquip(CONST_EQ_DESC) = strServiceDesc
         pDataEquip(CONST_EQ_ID) = strServiceTableDetailID
         If Not mCArrayEquip.Add(pDataEquip) Then
            GoTo BEFORE_EXIT
         End If
      Else
         pDataTool(CONST_TOOL_SELECT) = "0"
         pDataTool(CONST_TOOL_DESC) = strServiceDesc
         pDataTool(CONST_TOOL_ID) = strServiceTableDetailID
         If Not mCArrayTool.Add(pDataTool) Then
            GoTo BEFORE_EXIT
         End If
      End If

   Next i
   
   mCGridExEquip.Rebind
   grdDataEquip.ColumnAutoResize = True
   mCGridExTool.Rebind
   grdDataTool.ColumnAutoResize = True
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True
   
   GetServiceTable0 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceTable0")
   err.Raise gErrhandler.LastErrNo, "GetServiceTable0", gErrhandler.LastErrMsg
End Function

Private Function ValidateHeadData() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   ValidateHeadData = False
   
   If Not ValidateOrgCode() Then
      Me.Enabled = True
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(txtOrgName.Text) = 0 Then
      If Not GetOrgCode Then
         Me.Enabled = True
         If mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Date(mskDate.Text, True, , "วันที่เอกสาร") Then
      Me.Enabled = True
      If mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If DateCompare(mP608Date, mskDate.Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, "วันที่เอกสาร", " วันที่เอกสารต้องไม่น้อยกว่าวันที่ พ.6-08 (" & mP608Date & ")"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If chkDocStatus.value = 1 Then
      If Not optEng_Y.value And Not optEng_N.value Then
         MsgBox GetMsg(Reguire_OptionButton, "ให้บริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If optEng_Y.Enabled Then
            optEng_Y.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   
      If optEng_Y.value Then
         If Left$(Trim$(txtServiceCode.Text), 1) <> "2" Then
            If Len(txtMeterActual.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "มิเตอร์"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtMeterActual.Enabled Then
                  txtMeterActual.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Val(txtMeterActual.Text) = 0 Then
               MsgBox GetMsg(Invalid_Data, "มิเตอร์"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtMeterActual.Enabled Then
                  txtMeterActual.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      
      If Len(cboServiceBossName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "หัวหน้าหน่วยบริการหล่อลื่น"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(3) = True
         If cboServiceBossName.Enabled Then
            cboServiceBossName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If optEng_Y.value Then
         If mCArrayEng.ItemCount = 0 Then
            MsgBox GetMsg(Missing_Data, "ข้อมูลผู้ซ่อม อย่างน้อย 1 คน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If cmdAddEng.Enabled And cmdAddEng.Visible Then
               cmdAddEng.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
   End If
   
   If chkFlagForE4.value = 1 Then
      If Len(txtRemark.Text) = 0 Then
         MsgBox "ต้องการส่งข้อเสนอแนะไประบบซ่อมบำรุง " & GetMsg(Missing_Data, "ข้อเสนอแนะ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(3) = True
         If txtRemark.Enabled Then
            txtRemark.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
     
   If chkDocStatus.value = 1 Then
      If optEng_Y.value Then
         
         If Len(cboCheckName1_Y.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชมท./ช่างผู้ควบคุม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If cboCheckName1_Y.Enabled Then
               cboCheckName1_Y.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If Len(cboCheckName2_Y.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "PS/FDR"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If cboCheckName2_Y.Enabled Then
               cboCheckName2_Y.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If Not Validate_Date(mskDate_Y.Text, True, , "วันที่ปิดงาน") Then
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If mskDate_Y.Enabled Then
               mskDate_Y.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If DateCompare(mskDate.Text, mskDate_Y.Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ปิดงาน", " วันที่ปิดงานต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If mskDate_Y.Enabled Then
               mskDate_Y.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Else
         
         If Len(cboCheckName_N.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชมท./ช่างผู้ควบคุม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If cboCheckName_N.Enabled Then
               cboCheckName_N.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If Not Validate_Date_MaskEd(mskDate_N, "วันที่ปิดงาน", True) Then
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If mskDate_N.Enabled Then
               mskDate_N.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If DateCompare(mskDate.Text, mskDate_N.Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ปิดงาน", " วันที่ปิดงานต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(3) = True
            If mskDate_N.Enabled Then
               mskDate_N.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Call cls.AddCombo(cboDriverName)
   Call cls.AddCombo(cboServiceBossName)
   
   If chkDocStatus.value = 1 Then
      If optEng_Y.value = True Then
         Call cls.AddCombo(cboCheckName1_Y)
         Call cls.AddCombo(cboCheckName2_Y)
      Else
         Call cls.AddCombo(cboCheckName_N)
      End If
   Else
      Call cls.AddCombo(cboCheckName1_Y)
      Call cls.AddCombo(cboCheckName2_Y)
   End If
   
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateHeadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHeadData")
   err.Raise gErrhandler.LastErrNo, "ValidateHeadData", gErrhandler.LastErrMsg
End Function

Private Function InsertServiceTable() As Boolean
On Error GoTo ErrHandle

   InsertServiceTable = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim lngCode As Long
   Dim lngRowCount As Long
   
   Dim strDetailType As String
   Dim strServiceDesc As String
   Dim strStatus As String
   
   Dim strEngineerID As String
   Dim strCardID As String
   Dim strFirstName As String
   Dim strLastName As String
   Dim strManHour As String
   Dim strUnitCost As String

   InsertServiceTable = False
   
   strServiceName = "E3_InsServiceTable"
   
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
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_ORDER_D_ID", mServiceOrderDetailID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID_OPERATE", mOrgId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "METER_ACTUAL_D", CStr(Val(txtMeterActual.Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DRIVER_NAME", Trim$(cboDriverName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK_EQ", Trim$(txtRemarkEquip.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK_TOOL", Trim$(txtRemarkTool.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_E4", IIf(chkFlagForE4.value = 1, "Y", "N")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_BOSS_NAME", Trim$(cboServiceBossName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", IIf(chkDocStatus.value = 1, gReqStatus.Close, gReqStatus.Open)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "CHECK_NAME1", Trim$(cboCheckName1_Y.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CHECK_NAME2", Trim$(cboCheckName2_Y.Text)) Then
      GoTo BEFORE_EXIT
   End If
         
   If chkDocStatus.value = 1 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_OBSTACLE", IIf(optEng_Y.value, "N", "Y")) Then '08/06/2547
         GoTo BEFORE_EXIT
      End If
      If optEng_Y.value Then
         If Not SASDAddVar(gSASc, lngSin, "CHECK_DATETIME", DateDMY2YMD(mskDate_Y.Text)) Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not SASDAddVar(gSASc, lngSin, "CHECK_NAME1", Trim$(cboCheckName_N.Text)) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSASc, lngSin, "CHECK_DATETIME", DateDMY2YMD(mskDate_N.Text)) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSASc, lngSin, "OBSTACLE", Trim$(txtObstacle.Text)) Then
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "FLAG_OBSTACLE", "N") Then
         GoTo BEFORE_EXIT
      End If
   End If

   lngRowCount = 0
   
   strDetailType = DETAIL_TYPE_EQUIPMENT_FLAG
   For i = 1 To mCArrayEquip.ItemCount
      strServiceDesc = mCArrayEquip.data(grdDataEquip.RowIndex(i), CONST_EQ_DESC)
      strStatus = IIf(mCArrayEquip.data(grdDataEquip.RowIndex(i), CONST_EQ_SELECT) = "1", "Y", "N")
      If Not SASDAddVar_Array(gSASc, lngSin, "DETAIL_TYPE", strDetailType, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "SERVICE_DESC", strServiceDesc, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "STATUS", strStatus, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      lngRowCount = lngRowCount + 1
   Next i
   
   strDetailType = DETAIL_TYPE_TOOL_FLAG
   For i = 1 To mCArrayTool.ItemCount
      strServiceDesc = mCArrayTool.data(grdDataTool.RowIndex(i), CONST_TOOL_DESC)
      strStatus = IIf(mCArrayTool.data(grdDataTool.RowIndex(i), CONST_EQ_SELECT) = "1", "Y", "N")
      If Not SASDAddVar_Array(gSASc, lngSin, "DETAIL_TYPE", strDetailType, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "SERVICE_DESC", strServiceDesc, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "STATUS", strStatus, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      lngRowCount = lngRowCount + 1
   Next i

   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_N", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = 0
   For i = 1 To mCArrayEng.ItemCount

      strEngineerID = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_ENGINEER_ID)
      strCardID = ReplaceMask(mCArrayEng.data(grdDataEng.RowIndex(i), CONST_CARD_ID))

      strFirstName = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_FIRSTLAST_NAME)
      If strFirstName <> "" Then
         strFirstName = Left(strFirstName, InStr(1, strFirstName, " ", vbTextCompare))
      End If

      strLastName = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_FIRSTLAST_NAME)
      If strLastName <> "" Then
         strLastName = Right(strLastName, Len(strLastName) - InStr(1, strLastName, " ", vbTextCompare))
      End If
      strManHour = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_HOUR)
      'strUnitCost = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_)

      If Not SASDAddVar_Array(gSASc, lngSin, "ENGINEER_ID", strEngineerID, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "CARD_ID", strCardID, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "FIRSTNAME", strFirstName, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "LASTNAME", strLastName, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "MAN_HOUR", strManHour, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If

      lngRowCount = lngRowCount + 1
      
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_M", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout, lngCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mServiceTableID = gSASc.SASDGetValue(lngSout, "SERVICE_TABLE_ID")
   
   InsertServiceTable = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertServiceTable")
   err.Raise gErrhandler.LastErrNo, "InsertServiceTable", gErrhandler.LastErrMsg
End Function

Private Function UpdateServiceTable() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceTableID As String
   Dim i As Long
   Dim lngRowCount As Long
   
   Dim strDetailType As String
   Dim strServiceTableDeatailID As String
   Dim strStatus As String
   
   Dim strEngineerID As String
   Dim strCardID As String
   Dim strFirstName As String
   Dim strLastName As String
   Dim strManHour As String
   Dim strUnitCost As String

   UpdateServiceTable = False

   strServiceName = "E3_UpdServiceTable"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mServiceTableID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID_OPERATE", mOrgId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "METER_ACTUAL_D", CStr(Val(txtMeterActual.Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DRIVER_NAME", Trim$(cboDriverName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK_EQ", Trim$(txtRemarkEquip.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK_TOOL", Trim$(txtRemarkTool.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_E4", IIf(chkFlagForE4.value = 1, "Y", "N")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_BOSS_NAME", Trim$(cboServiceBossName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", IIf(chkDocStatus.value = 1, gReqStatus.Close, gReqStatus.Open)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "CHECK_NAME1", Trim$(cboCheckName1_Y.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CHECK_NAME2", Trim$(cboCheckName2_Y.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If chkDocStatus.value = 1 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_OBSTACLE", IIf(optEng_Y.value, "N", "Y")) Then '08/06/2547
         GoTo BEFORE_EXIT
      End If
      If optEng_Y.value Then
         If Not SASDAddVar(gSASc, lngSin, "CHECK_DATETIME", DateDMY2YMD(mskDate_Y.Text)) Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not SASDAddVar(gSASc, lngSin, "CHECK_NAME1", Trim$(cboCheckName_N.Text)) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSASc, lngSin, "CHECK_DATETIME", DateDMY2YMD(mskDate_N.Text)) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSASc, lngSin, "OBSTACLE", Trim$(txtObstacle.Text)) Then
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "FLAG_OBSTACLE", "N") Then
         GoTo BEFORE_EXIT
      End If
   End If

   lngRowCount = 0
   
   strDetailType = DETAIL_TYPE_EQUIPMENT_FLAG
   For i = 1 To mCArrayEquip.ItemCount
      strServiceTableDeatailID = mCArrayEquip.data(grdDataEquip.RowIndex(i), CONST_EQ_ID)
      strStatus = IIf(mCArrayEquip.data(grdDataEquip.RowIndex(i), CONST_EQ_SELECT) = "1", "Y", "N")
      If Not SASDAddVar_Array(gSASc, lngSin, "SERVICE_TABLE_D_ID", strServiceTableDeatailID, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "STATUS", strStatus, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      lngRowCount = lngRowCount + 1
   Next i
   
   strDetailType = DETAIL_TYPE_TOOL_FLAG
   For i = 1 To mCArrayTool.ItemCount
      strServiceTableDeatailID = mCArrayTool.data(grdDataTool.RowIndex(i), CONST_TOOL_ID)
      strStatus = IIf(mCArrayTool.data(grdDataTool.RowIndex(i), CONST_TOOL_SELECT) = "1", "Y", "N")
      If Not SASDAddVar_Array(gSASc, lngSin, "SERVICE_TABLE_D_ID", strServiceTableDeatailID, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "STATUS", strStatus, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      lngRowCount = lngRowCount + 1
   Next i

   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_N", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = 0
   For i = 1 To mCArrayEng.ItemCount

      strEngineerID = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_ENGINEER_ID)
      strCardID = ReplaceMask(mCArrayEng.data(grdDataEng.RowIndex(i), CONST_CARD_ID))
      strFirstName = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_FIRST_NAME)
      strLastName = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_LAST_NAME)
      strManHour = mCArrayEng.data(grdDataEng.RowIndex(i), CONST_HOUR)

      If Not SASDAddVar_Array(gSASc, lngSin, "ENGINEER_ID", strEngineerID, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "CARD_ID", strCardID, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "FIRSTNAME", strFirstName, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "LASTNAME", strLastName, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "MAN_HOUR", strManHour, lngRowCount) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "UNIT_COST", "", lngRowCount) Then
         GoTo BEFORE_EXIT
      End If

      lngRowCount = lngRowCount + 1
      
   Next i
   
   If lngRowCount <= 0 Then
      'MsgBox GetMsg(Missing_Data, "ข้อมูลผู้ซ่อม อย่างน้อย 1 คน"), vbExclamation, MSG_TITLE_EXCLAMATION
      'GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_M", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateServiceTable = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateServiceTable")
   err.Raise gErrhandler.LastErrNo, "UpdateServiceTable", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(Optional pNotClear As Boolean = False)
On Error GoTo ErrHandle

   Dim blnFraEnabled As Boolean
   
   If mMode = Add Then
      
      blnFraEnabled = True
      
      grdDataEquip.Enabled = True
      grdDataTool.Enabled = True
      grdDataEng.Enabled = True
      
      chk104.Enabled = False
      cmd104.Enabled = False
      cmdView104.Enabled = False
      
      cmdAdd.Enabled = False
      cmdAdd.Visible = True
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdEdit.Visible = False
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdDelete.Visible = False
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdSearch.Visible = False
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdPrint.Visible = False
      cmdSave.Enabled = True
      cmdSave.Visible = True
      cmdCancel.Enabled = True
      cmdCancel.Visible = True
      cmdExit.Enabled = True
      cmdExit.Visible = False
   
      cmd104.Enabled = False
      chk104.Enabled = False
      cmdView104.Enabled = False
   
      If Not pNotClear Then
         Call ClearAllText
         Call ClearHeadText
         txtDocNo.Text = ""
         mP608Date = ""
   
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
      End If
   
   ElseIf mMode = Edit Then
   
      blnFraEnabled = True
      
      grdDataEquip.Enabled = True
      grdDataTool.Enabled = True
      grdDataEng.Enabled = True
      
      chk104.Enabled = True
      cmd104.Enabled = cBoolTag(cmd104.tag)
      cmdView104.Enabled = cBoolTag(cmdView104.tag)
      
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = False
      cmdEdit.Enabled = False
      cmdEdit.Visible = True
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdDelete.Visible = False
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdSearch.Visible = False
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdPrint.Visible = False
      cmdSave.Enabled = True
      cmdSave.Visible = True
      cmdCancel.Enabled = True
      cmdCancel.Visible = True
      cmdExit.Enabled = True
      cmdExit.Visible = False
      
      cmd104.Enabled = False
      chk104.Enabled = False
      cmdView104.Enabled = False
   
      'txtUpdateDate.Text = ""
      'txtUpdater.Text = ""
'      fraEng_Y.Visible = True
'      fraEng_N.Visible = False
'      lblDate(1).Visible = False
'      mskDate_Y.Visible = False
'      cmdDate_Y.Visible = False
   
   ElseIf mMode = Initial Then
   
      blnFraEnabled = False
      
      grdDataEquip.Enabled = True
      grdDataTool.Enabled = True
      grdDataEng.Enabled = True
      
      chk104.Enabled = False
      cmd104.Enabled = False
      cmdView104.Enabled = False
      
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = True
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdEdit.Visible = False
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdDelete.Visible = False
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdSearch.Visible = True
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdPrint.Visible = False
      cmdSave.Enabled = False
      cmdSave.Visible = False
      cmdCancel.Enabled = False
      cmdCancel.Visible = False
      cmdExit.Enabled = True
      cmdExit.Visible = True
      
      cmd104.Enabled = False
      chk104.Enabled = False
      cmdView104.Enabled = False
      
      fraEng_Y.Visible = True
      lblDate(1).Visible = False
      mskDate_Y.Visible = False
      cmdDate_Y.Visible = False
      
      mCArrayEng.Clear
      mCGridExEng.Rebind
      grdDataEng.ColumnAutoResize = True
      mCArrayEquip.Clear
      mCGridExEquip.Rebind
      grdDataEquip.ColumnAutoResize = True
      mCArrayPart.Clear
      mCGridExPart.Rebind
      grdDataPart.ColumnAutoResize = True
      mCArrayTool.Clear
      mCGridExTool.Rebind
      grdDataTool.ColumnAutoResize = True
      Call ClearAllText
      Call ClearHeadText
   
   ElseIf mMode = Ready Then
   
      blnFraEnabled = False
      
      grdDataEquip.Enabled = True
      grdDataTool.Enabled = True
      grdDataEng.Enabled = True
      
      If chkDocStatus.value = 1 Then
         chk104.Enabled = False
         cmd104.Enabled = False
      Else
         chk104.Enabled = True
         cmd104.Enabled = cBoolTag(cmd104.tag)
      End If
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = True
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdEdit.Visible = True
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdDelete.Visible = True
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdSearch.Visible = True
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdPrint.Visible = True
      cmdSave.Enabled = False
      cmdSave.Visible = False
      cmdCancel.Enabled = False
      cmdCancel.Visible = False
      cmdExit.Enabled = True
      cmdExit.Visible = True
      
      If mFlagObstacle Then
         fraEng_Y.Visible = False
         fraEng_N.Visible = True
      Else
         fraEng_Y.Visible = True
         fraEng_N.Visible = False
      End If
      
      If chkDocStatus.value = 1 Then
         lblDate(1).Visible = True
         mskDate_Y.Visible = True
         cmdDate_Y.Visible = True
         lblDate(2).Visible = True
         mskDate_N.Visible = True
         cmdDate_N.Visible = True
      Else
         lblDate(1).Visible = False
         mskDate_Y.Visible = False
         cmdDate_Y.Visible = False
         lblDate(2).Visible = False
         mskDate_N.Visible = False
         cmdDate_N.Visible = False
      End If
            
      
      If mCArrayPart.ItemCount > 0 Then
         cmdView104.Enabled = cBoolTag(cmdView104.tag)
      Else
         cmdView104.Enabled = False
      End If
      
'      Select Case mDocSTATUS
'         Case CONST_DOC_STATUS_CLOSE
'            cmdEdit.enabled = False
'            cmdDelete.enabled = False
'
'         Case CONST_DOC_STATUS_OPEN
'            cmdEdit.enabled = True
'            cmdDelete.enabled = True
'
'      End Select
      
      
   End If
   
   txtOrgName.Locked = Not blnFraEnabled
   mskOrgCode.Enabled = blnFraEnabled
   cmdOrg.Enabled = blnFraEnabled
   txtMeterActual.Locked = Not blnFraEnabled
   mskDate.Enabled = blnFraEnabled
   cmdDate.Enabled = blnFraEnabled
   cboDriverName.Enabled = blnFraEnabled
   
   chkEquip.Enabled = blnFraEnabled
   txtRemarkEquip.Locked = Not blnFraEnabled
   chkTool.Enabled = blnFraEnabled
   txtRemarkTool.Locked = Not blnFraEnabled
   txtRemark.Locked = Not blnFraEnabled
   
   cboServiceBossName.Enabled = blnFraEnabled
   chkFlagForE4.Enabled = blnFraEnabled
   chkDocStatus.Enabled = blnFraEnabled
   optEng_Y.Enabled = blnFraEnabled
   optEng_N.Enabled = blnFraEnabled
   cboCheckName1_Y.Enabled = blnFraEnabled
   cboCheckName2_Y.Enabled = blnFraEnabled
   mskDate_Y.Enabled = blnFraEnabled
   cmdDate_Y.Enabled = blnFraEnabled
   txtObstacle.Locked = Not blnFraEnabled
   cboCheckName_N.Enabled = blnFraEnabled
   cmdDate_N.Enabled = blnFraEnabled
   mskDate_N.Enabled = blnFraEnabled
   
   Me.Enabled = True
   fraEng1.Enabled = True
   fraEng2.Enabled = True
   fraEng_Y.Enabled = True
   fraEng_N.Enabled = True
   fraPart1.Enabled = True


   'fraEng.Enabled = Not blnFraEnabled
'      cboName.Locked = cboName.Locked Or Not blnFraEnabled
      cboName.Enabled = cboName.Enabled And blnFraEnabled
      mskCardID.Enabled = mskCardID.Enabled And blnFraEnabled
      txtHour.Locked = txtHour.Locked Or Not blnFraEnabled
      cboMin.Enabled = cboMin.Enabled And blnFraEnabled
   
      cmdAddEng.Enabled = cmdAddEng.Enabled And blnFraEnabled
      cmdEditEng.Enabled = cmdEditEng.Enabled And blnFraEnabled
      cmdDelEng.Enabled = cmdDelEng.Enabled And blnFraEnabled
      cmdOKEng.Enabled = cmdOKEng.Enabled And blnFraEnabled
      cmdCancelEng.Enabled = cmdCancelEng.Enabled And blnFraEnabled
      cmdCardID.Enabled = cmdCardID.Enabled And blnFraEnabled
      
   Call SetCommandOrg
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetCommandOrg()
On Error GoTo ErrHandle

   If mDisabledAllCommand Then
      cmdAdd.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      
      cmdView104.Enabled = False
      cmd104.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCommandOrg")
   err.Raise gErrhandler.LastErrNo, "SetCommandOrg", gErrhandler.LastErrMsg
End Sub

Private Sub ClearHeadText(Optional ByVal pDefaultOrg As Boolean = True)
On Error GoTo ErrHandle

   Call ClearMsk_DOH_Code(mskMachineNo)
   If pDefaultOrg Then
      mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtOrgName.Text = gUser.ORG_NAME
   Else
      mskOrgCode.Text = gConstOrgAddressFormat
      txtOrgName.Text = ""
   End If
   mOrgId = gUser.ORG_ID
   txtServiceCode.Text = ""
   txtMeterActualT.Text = ""
   txtMeterActual.Text = ""
   txtMeterDefine.Text = ""
   cboDriverName.Text = ""
   mskDate.Text = gConstMskDate
   
   chk104.value = 0
   chkEquip.value = 0
   chkFlagForE4.value = 0
   chkTool.value = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearHeadText")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearAllText()
On Error GoTo ErrHandle
      
      txtCreater.Text = ""
      txtCreateDate.Text = ""
      txtUpdateDate.Text = ""
      txtUpdater.Text = ""
      txtRemark.Text = ""
      
      cboDriverName.Text = ""
      cboName.Text = ""
      cboServiceBossName.Text = ""

      
      chkFlagForE4.value = 0
      chkDocStatus.value = 0
      optEng_Y.value = True
      
      fraEng_Y.Visible = True
      lblDate(1).Visible = False
      mskDate_Y.Visible = False
      cmdDate_Y.Visible = False
      
      fraEng_N.Visible = False
      cboCheckName1_Y.TextStamp ("")
      cboCheckName2_Y.TextStamp ("")
      mskDate_Y.Text = gConstMskDate
      txtObstacle.Text = ""
      cboCheckName_N.TextStamp ("")
      mskDate_N.Text = gConstMskDate
      
      chk104.value = 0
      txtRemarkEquip.Text = ""
      txtRemarkTool.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearAllText")
   err.Raise gErrhandler.LastErrNo, "clearAllText", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridEng()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridExEng = New CGridEX
   Set mCArrayEng = New CGrdArray

   Call Grid_Init_Default(grdDataEng, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประจำตัว", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ-นามสกุล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมง", 1, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FIRSTNAME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "LASTNAME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ENGINEER_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 10

   Call CrateGrid(grdDataEng, m_GXColumns, m_TotalWidth)
   Call mCArrayEng.init(CONST_ENG_COUNT)
   Call mCGridExEng.InitObject(grdDataEng, mCArrayEng, , False)
   
   mCGridExEng.AutoSortColumn = False
   mCGridExEng.NotColumnResize = False
   grdDataEng.ColumnAutoResize = True
   grdDataEng.AllowEdit = False
   grdDataEng.AllowAddNew = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridEng")
   err.Raise gErrhandler.LastErrNo, "InitGridEng", gErrhandler.LastErrMsg
End Sub

Private Function GetEngineer() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strCardID As String

   GetEngineer = False
   
   strServiceName = "E3_SrhEngineer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = "1"
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskCardID.Text = gConstCardIDFormat Then
      strCardID = ""
   Else
      strCardID = Replace(mskCardID.Text, "-", "")
   End If
   If Not SASDAddVar(gSASc, lngSin, "CARD_ID", strCardID) Then
      GoTo BEFORE_EXIT
   End If
'   If Not SASDAddVar(gSASc, lngSin, "FIRSTNAME_LIKE", "N") Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, lngSin, "LASTNAME_LIKE", "N") Then
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim pData(CONST_ENG_COUNT - 1) As String
  
   mskCardID.Text = FormatMask(Replace(SASDGetValue(gSASc, lngSout, "CARD_ID"), "|", ""), gConstCardIDMask)
   mEngineerID = Replace(SASDGetValue(gSASc, lngSout, "ENGINEER_ID"), "|", "")
   mFirstName = Replace(SASDGetValue(gSASc, lngSout, "FIRSTNAME"), "|", "")
   mLastName = Replace(SASDGetValue(gSASc, lngSout, "LASTNAME"), "|", "")
   cboName.Text = mFirstName & " " & mLastName
   
   GetEngineer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEngineer")
   err.Raise gErrhandler.LastErrNo, "GetEngineer", gErrhandler.LastErrMsg
End Function

Private Function GetMin() As String
On Error GoTo ErrHandle

   Dim strMin As String
   Dim dblMin As Double
   
   strMin = cboMin.List(cboMin.listindex)
   dblMin = Val(txtHour.Text) + (Val(strMin) / 60)
   
   GetMin = Format$(dblMin, "0.0")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMin")
   err.Raise gErrhandler.LastErrNo, "GetMin", gErrhandler.LastErrMsg
End Function

Private Sub AddEngineer()
On Error GoTo ErrHandle

   Dim pData() As String

   ReDim pData(CONST_ENG_COUNT - 1) As String
 
   pData(CONST_ENG_ORDER) = mCArrayEng.ItemCount + 1
   pData(CONST_FIRSTLAST_NAME) = cboName.Text
   pData(CONST_CARD_ID) = mskCardID.Text
   pData(CONST_HOUR) = GetMin
   
   pData(CONST_FIRST_NAME) = mFirstName
   pData(CONST_LAST_NAME) = mLastName
   pData(CONST_ENGINEER_ID) = mEngineerID
   
   If Not mCArrayEng.Add(pData) Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddEngineer")
   err.Raise gErrhandler.LastErrNo, "AddEngineer", gErrhandler.LastErrMsg
End Sub

Private Sub EditEngineer()
On Error GoTo ErrHandle

   Dim strDetailType As String
   Dim strDetailTypeFlag As String
   Dim pData() As String
   
   ReDim pData(CONST_ENG_COUNT - 1) As String
      
   mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_FIRSTLAST_NAME) = cboName.Text
   mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_CARD_ID) = mskCardID.Text
   mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_HOUR) = GetMin
   
   mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_FIRST_NAME) = mFirstName
   mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_LAST_NAME) = mLastName
   mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_ENGINEER_ID) = mEngineerID
   
   Call grdDataEng.RefreshRowIndex(grdDataEng.RowIndex(grdDataEng.row))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditEngineer")
   err.Raise gErrhandler.LastErrNo, "EditEngineer", gErrhandler.LastErrMsg
End Sub

Private Sub RemoveEngineer()
On Error GoTo ErrHandle

   Dim lngRow As Long

   If mCArrayEng.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdDataEng.RowIndex(grdDataEng.row)
   mCArrayEng.Remove grdDataEng.RowIndex(grdDataEng.row)
   mCGridExEng.Rebind
   
   Call RefreshEngOrder
   grdDataEng.row = lngRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveEngineer")
   err.Raise gErrhandler.LastErrNo, "RemoveEngineer", gErrhandler.LastErrMsg
End Sub

Private Sub FillDataEng()
On Error GoTo ErrHandle

   Dim lngMin As Long
   Dim strHour As String
   Dim aHour() As String

   If mCArrayEng.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   If grdDataEng.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
 
   cboName.Text = mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_FIRSTLAST_NAME)
   mFirstName = mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_FIRST_NAME)
   mLastName = mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_LAST_NAME)
   mskCardID.Text = mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_CARD_ID)
   mEngineerID = mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_ENGINEER_ID)
   strHour = mCArrayEng.data(grdDataEng.RowIndex(grdDataEng.row), CONST_HOUR)
   aHour = Split(strHour, ".")
   txtHour.Text = aHour(0)
   If UBound(aHour) > 0 Then
      lngMin = (Val(aHour(1)) * 60) / 10
   Else
      lngMin = 0
   End If
   cboMin.listindex = FindItemComboBox(cboMin, CStr(lngMin))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataEng")
   err.Raise gErrhandler.LastErrNo, "FillDataEng", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid(pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long
   
   lngResult = mCArrayEng.FindItem(CONST_ENGINEER_ID, pID)
   If lngResult > 0 Then
      grdDataEng.row = lngResult
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub
Private Sub cboName_Change()
   Dim temp As String
   temp = cboName.Text2
   mFirstName = cboName.TextFirst
   mLastName = cboName.TextLast
   If Len(temp) = 13 And temp <> "" Then
      temp = FormatCardId(temp)
      mskCardID.Text = temp
      mEngineerID = cboName.value
   Else
      mskCardID.Text = gConstCardIDFormat
   End If
End Sub

Private Sub cboName_Click()
   Dim temp As String
   temp = cboName.Text2
   mFirstName = cboName.TextFirst
   mLastName = cboName.TextLast
   If Len(temp) = 13 And temp <> "" Then
      temp = FormatCardId(temp)
      mskCardID.Text = temp
      mEngineerID = cboName.value
   Else
      mskCardID.Text = gConstCardIDFormat
   End If
End Sub

Private Sub SetModeEng()
On Error GoTo ErrHandle

   Dim blnFraHeadEnabled As Boolean

   If mModeEng = Add Then
          
      blnFraHeadEnabled = False
          
      cmdAddEng.Enabled = False
      cmdAddEng.Visible = False
      cmdEditEng.Enabled = True
      cmdEditEng.Visible = False
      cmdDelEng.Enabled = True
      cmdDelEng.Visible = False
      cmdOKEng.Enabled = True
      cmdOKEng.Visible = True
      cmdCancelEng.Enabled = True
      cmdCancelEng.Visible = True
      
      mskCardID.Text = gConstCardIDFormat
      cboName.Text = ""
      txtHour.Text = ""
      If cboMin.ListCount > 0 Then
         cboMin.listindex = 0
      End If
      
      Me.Enabled = True
      mskCardID.Enabled = True
      mskCardID.SetFocus
      
      grdDataEng.Enabled = False
      cboName.Enabled = True
      mskCardID.Enabled = True
      cmdCardID.Enabled = True
      txtHour.Locked = False
      cboMin.Enabled = True
      
   ElseIf mModeEng = Edit Then
   
      blnFraHeadEnabled = False
   
      cmdAddEng.Enabled = True
      cmdAddEng.Visible = False
      cmdEditEng.Enabled = False
      cmdEditEng.Visible = False
      cmdDelEng.Enabled = True
      cmdDelEng.Visible = False
      cmdOKEng.Enabled = True
      cmdOKEng.Visible = True
      cmdCancelEng.Enabled = True
      cmdCancelEng.Visible = True
      
      grdDataEng.Enabled = False
      cboName.Enabled = True
      mskCardID.Enabled = True
      cmdCardID.Enabled = True
      txtHour.Locked = False
      cboMin.Enabled = True
   
   ElseIf mModeEng = Initial Then
   
      blnFraHeadEnabled = True
   
      cmdAddEng.Enabled = True
      cmdAddEng.Visible = True
      cmdEditEng.Enabled = True
      cmdEditEng.Visible = False
      cmdDelEng.Enabled = True
      cmdDelEng.Visible = False
      cmdOKEng.Enabled = False
      cmdOKEng.Visible = False
      cmdCancelEng.Enabled = False
      cmdCancelEng.Visible = False
      
      mskCardID.Text = gConstCardIDFormat
      cboName.Text = ""
      txtHour.Text = ""
      cboMin.listindex = -1
      
      grdDataEng.Enabled = True
      cboName.Enabled = False
      mskCardID.Enabled = False
      cmdCardID.Enabled = False
      txtHour.Locked = True
      cboMin.Enabled = False
   
   ElseIf mModeEng = Ready Then
   
      blnFraHeadEnabled = True
   
      cmdAddEng.Enabled = True
      cmdAddEng.Visible = True
      cmdEditEng.Enabled = True
      cmdEditEng.Visible = True
      cmdDelEng.Enabled = True
      cmdDelEng.Visible = True
      cmdOKEng.Enabled = False
      cmdOKEng.Visible = False
      cmdCancelEng.Enabled = False
      cmdCancelEng.Visible = False
      
      If mCArrayEng.ItemCount > 0 Then
         grdDataEng.Enabled = True
         cboName.Enabled = True
         mskCardID.Enabled = True
         cmdCardID.Enabled = True
         txtHour.Locked = False
         cboMin.Enabled = True
      Else
         grdDataEng.Enabled = False
         cboName.Enabled = False
         mskCardID.Enabled = False
         cmdCardID.Enabled = False
         txtHour.Locked = True
         cboMin.Enabled = False
      End If
   
   End If
   
   txtHour.TabStop = Not txtHour.Locked
   
'   Me.Enabled = True
'   fraHead.Enabled = True
'
'   SmartTab1.Enabled = blnFraHeadEnabled
'
'   txtOrgName.Locked = txtOrgName.Locked Or Not blnFraHeadEnabled
'   cmdOrg.Enabled = cmdOrg.Enabled And blnFraHeadEnabled
'   txtMeterActual.Locked = txtMeterActual.Locked Or Not blnFraHeadEnabled
'   mskDate.Enabled = mskDate.Enabled And blnFraHeadEnabled
'   cmdDate.Enabled = cmdDate.Enabled And blnFraHeadEnabled
'
'   txtRemark.Locked = txtRemark.Locked Or Not blnFraHeadEnabled
'   cboServiceBossName.Locked = cboServiceBossName.Locked Or Not blnFraHeadEnabled
'   chkFlagForE4.Enabled = chkFlagForE4.Enabled And blnFraHeadEnabled
'   chkDocStatus.Enabled = chkDocStatus.Enabled And blnFraHeadEnabled
'   optEng_Y.Enabled = optEng_Y.Enabled And blnFraHeadEnabled
'   optEng_N.Enabled = optEng_N.Enabled And blnFraHeadEnabled
'   cboCheckName1_Y.Locked = cboCheckName1_Y.Locked Or Not blnFraHeadEnabled
'   cboCheckName2_Y.Locked = cboCheckName2_Y.Locked Or Not blnFraHeadEnabled
'   mskDate_Y.Enabled = mskDate_Y.Enabled And blnFraHeadEnabled
'   cmdDate_Y.Enabled = cmdDate_Y.Enabled And blnFraHeadEnabled
'   txtObstacle.Locked = txtObstacle.Locked Or Not blnFraHeadEnabled
'   cboCheckName_N.Locked = cboCheckName_N.Locked Or Not blnFraHeadEnabled
'   mskDate_N.Enabled = mskDate_N.Enabled And blnFraHeadEnabled
'   cmdDate_N.Enabled = cmdDate_N.Enabled And blnFraHeadEnabled
'
'   cmdAdd.Enabled = cmdAdd.Enabled And blnFraHeadEnabled
'   cmdEdit.Enabled = cmdEdit.Enabled And blnFraHeadEnabled
'   cmdDelete.Enabled = cmdDelete.Enabled And blnFraHeadEnabled
'   cmdSearch.Enabled = cmdSearch.Enabled And blnFraHeadEnabled
'   CmdPrint.Enabled = CmdPrint.Enabled And blnFraHeadEnabled
'   cmdSave.Enabled = cmdSave.Enabled And blnFraHeadEnabled
'   cmdCancel.Enabled = cmdCancel.Enabled And blnFraHeadEnabled

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeEng")
   err.Raise gErrhandler.LastErrNo, "SetModeEng", gErrhandler.LastErrMsg
End Sub

Private Sub RefreshEngOrder()
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 1 To mCArrayEng.ItemCount
      mCArrayEng.data(grdDataEng.RowIndex(i), CONST_ENG_ORDER) = CStr(i)
   Next i
   
   mCGridExEng.Rebind
   grdDataEng.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshEngOrder")
   err.Raise gErrhandler.LastErrNo, "RefreshEngOrder", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridEquip()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridExEquip = New CGridEX
   Set mCArrayEquip = New CGrdArray

   Call Grid_Init_Default(grdDataEquip, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการตรวจสอบ / ปรับเปลี่ยนส่วนเครื่องจักร", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 11

   Call CrateGrid(grdDataEquip, m_GXColumns, m_TotalWidth)
   Call mCArrayEquip.init(CONST_EQ_COUNT)
   Call mCGridExEquip.InitObject(grdDataEquip, mCArrayEquip, , False)
   
   mCGridExEquip.AutoSortColumn = False
   mCGridExEquip.NotColumnResize = False
   grdDataEquip.AllowEdit = False
   grdDataEquip.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridEquip")
   err.Raise gErrhandler.LastErrNo, "InitGridEquip", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridTool()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridExTool = New CGridEX
   Set mCArrayTool = New CGrdArray

   Call Grid_Init_Default(grdDataTool, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการตรวจสอบ / ปรับเปลี่ยนอุปกรณ์", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 11

   Call CrateGrid(grdDataTool, m_GXColumns, m_TotalWidth)
   Call mCArrayTool.init(CONST_TOOL_COUNT)
   Call mCGridExTool.InitObject(grdDataTool, mCArrayTool, , False)
   
   mCGridExTool.AutoSortColumn = False
   mCGridExTool.NotColumnResize = False
   grdDataTool.AllowEdit = False
   grdDataTool.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridTool")
   err.Raise gErrhandler.LastErrNo, "InitGridTool", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridPart()

On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridExPart = New CGridEX
   Set mCArrayPart = New CGrdArray

   Call Grid_Init_Default(grdDataPart, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขอะไหล่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสพัสดุ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 2, jgexAlignRight)
   
   m_TotalWidth = 11

   Call CrateGrid(grdDataPart, m_GXColumns, m_TotalWidth)
   Call mCArrayPart.init(CONST_PART_COUNT)
   Call mCGridExPart.InitObject(grdDataPart, mCArrayPart, , False)
   
   mCGridExPart.AutoSortColumn = False
   mCGridExPart.NotColumnResize = False
   grdDataPart.AllowEdit = False
   grdDataPart.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridPart")
   err.Raise gErrhandler.LastErrNo, "InitGridPart", gErrhandler.LastErrMsg
End Sub

Private Sub txtHour_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtHour)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtHour_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMeterActual_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtMeterActual)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeterActual_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub RefreshMode()
On Error GoTo ErrHandle

   mMode = Ready
   If mCArrayEng.ItemCount > 0 Then
      mModeEng = Ready
   Else
      mModeEng = Initial
   End If
   
   Call SetModeEng
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshMode")
   err.Raise gErrhandler.LastErrNo, "RefreshMode", gErrhandler.LastErrMsg
End Sub

Private Function GetLastName() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long

   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   GetLastName = False
   
   strServiceName = "E3_SrhServiceTable"
   
   mRequestName = ""
   mRequestPosition = ""
   mApproveName = ""
   mApprovePosition = ""
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   mRequestName = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
   mRequestPosition = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
   mApproveName = SASDGetValue(gSASc, lngSout, "APPROVE_NAME")
   mApprovePosition = SASDGetValue(gSASc, lngSout, "APPROVE_POSITION")
   
   GetLastName = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastName")
   err.Raise gErrhandler.LastErrNo, "GetLastName", gErrhandler.LastErrMsg
End Function


