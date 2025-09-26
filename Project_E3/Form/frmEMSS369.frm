VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS369 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS369.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancelApproveRecByTrans 
      Caption         =   "Dummy4"
      Height          =   300
      Left            =   7950
      TabIndex        =   57
      Top             =   6690
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdApproveRecByTrans 
      Caption         =   "Dummy3"
      Height          =   300
      Left            =   7740
      TabIndex        =   56
      Top             =   6540
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdCancelApproveTrans 
      Caption         =   "Dummy2"
      Height          =   300
      Left            =   6840
      TabIndex        =   55
      Top             =   6690
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdApproveTrans 
      Caption         =   "Dummy1"
      Height          =   300
      Left            =   6630
      TabIndex        =   54
      Top             =   6540
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdUpdateDoc2 
      Caption         =   "ยืนยันการรับโอน"
      Height          =   300
      Left            =   120
      TabIndex        =   53
      Top             =   6600
      Width           =   1900
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยืนยันการโอน"
      Height          =   300
      Left            =   4680
      TabIndex        =   48
      Top             =   6600
      Width           =   1700
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   30
      TabIndex        =   7
      Top             =   60
      Width           =   11655
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9660
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   6060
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
         Left            =   6660
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   6060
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
         Left            =   3540
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   6060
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
         Left            =   720
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   6060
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
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   1305
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   11415
         Begin VB.ComboBox cboToDesc 
            Height          =   315
            ItemData        =   "frmEMSS369.frx":0005
            Left            =   6690
            List            =   "frmEMSS369.frx":0007
            Style           =   2  'Dropdown List
            TabIndex        =   47
            Top             =   540
            Width           =   4005
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   10380
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7860
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5220
            Style           =   1  'Graphical
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3015
            Style           =   1  'Graphical
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1410
            TabIndex        =   23
            Top             =   180
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1410
            TabIndex        =   24
            Top             =   900
            Width           =   9255
            _ExtentX        =   16325
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtFromDesc 
            Height          =   315
            Left            =   1410
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   540
            Width           =   4095
            _ExtentX        =   7223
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4050
            TabIndex        =   28
            Top             =   180
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   6690
            TabIndex        =   30
            Top             =   180
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   9210
            TabIndex        =   44
            Top             =   180
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับโอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   8340
            TabIndex        =   45
            Top             =   210
            Width           =   795
         End
         Begin VB.Label lblToDesc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6405
            TabIndex        =   22
            Top             =   570
            Width           =   180
         End
         Begin VB.Label lblFromDesc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1035
            TabIndex        =   21
            Top             =   570
            Width           =   270
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่โอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   6015
            TabIndex        =   20
            Top             =   210
            Width           =   600
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   3630
            TabIndex        =   19
            Top             =   210
            Width           =   315
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   18
            Top             =   930
            Width           =   675
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "การโอนเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   390
            TabIndex        =   17
            Top             =   210
            Width           =   915
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4095
         Left            =   150
         TabIndex        =   31
         Top             =   1920
         Width           =   11415
         Begin VB.CommandButton cmdCancelItem 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   8760
            TabIndex        =   51
            Top             =   3270
            Width           =   1245
         End
         Begin VB.CommandButton cmdSaveItem 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   8760
            TabIndex        =   50
            Top             =   2910
            Width           =   1245
         End
         Begin VB.CommandButton cmdPetrolGrade 
            Caption         =   "..."
            Height          =   300
            Left            =   3960
            Style           =   1  'Graphical
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   2910
            Width           =   315
         End
         Begin VB.CommandButton cmdAddItem 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10050
            TabIndex        =   34
            Top             =   2910
            Width           =   1245
         End
         Begin VB.CommandButton cmdEditItem 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10050
            TabIndex        =   33
            Top             =   3270
            Width           =   1245
         End
         Begin VB.CommandButton cmdDeleteItem 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10050
            TabIndex        =   32
            Top             =   3630
            Width           =   1245
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2625
            Left            =   120
            TabIndex        =   36
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   4630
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
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS369.frx":0009
            Column(2)       =   "frmEMSS369.frx":00D1
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS369.frx":0175
            FormatStyle(2)  =   "frmEMSS369.frx":0255
            FormatStyle(3)  =   "frmEMSS369.frx":03B1
            FormatStyle(4)  =   "frmEMSS369.frx":0461
            FormatStyle(5)  =   "frmEMSS369.frx":0515
            FormatStyle(6)  =   "frmEMSS369.frx":05ED
            ImageCount      =   0
            PrinterProperties=   "frmEMSS369.frx":06A5
         End
         Begin EMS.SmartTextBox txtPetrolGradeCode 
            Height          =   315
            Left            =   1440
            TabIndex        =   37
            Top             =   2910
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.SmartTextBox txtRecQuantity 
            Height          =   315
            Left            =   1440
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   3630
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtPetrolGradeDesc 
            Height          =   315
            Left            =   4290
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   2910
            Width           =   3825
            _ExtentX        =   6747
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
         Begin EMS.SmartTextBox txtPetrolQuantity 
            Height          =   315
            Left            =   5370
            TabIndex        =   40
            Top             =   3630
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtGroup 
            Height          =   315
            Left            =   1440
            TabIndex        =   58
            Top             =   3270
            Width           =   2505
            _ExtentX        =   4419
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
         Begin VB.Label lblGroup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มน้ำมัน"
            Height          =   195
            Left            =   615
            TabIndex        =   59
            Top             =   3330
            Width           =   720
         End
         Begin VB.Label lblPetrolQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่โอน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4350
            TabIndex        =   46
            Top             =   3690
            Width           =   885
         End
         Begin VB.Label lblPetrolGrade 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสชนิดน้ำมัน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   300
            TabIndex        =   42
            Top             =   2970
            Width           =   1035
         End
         Begin VB.Label lblRecQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดคงเหลือ"
            Height          =   195
            Left            =   495
            TabIndex        =   41
            Top             =   3690
            Width           =   840
         End
      End
      Begin VB.Label lblDocStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7830
         TabIndex        =   52
         Top             =   1620
         Width           =   555
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5850
         TabIndex        =   16
         Top             =   6120
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8520
         TabIndex        =   15
         Top             =   6120
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   0
         Left            =   2670
         TabIndex        =   14
         Top             =   6120
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   6120
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   2
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   3
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4710
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9420
      TabIndex        =   5
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10560
      TabIndex        =   6
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10560
      TabIndex        =   49
      Top             =   6600
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS369"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS369"
Private Const FORM_TITLE = "โอนน้ำมันหล่อลื่น"
Private Const SCREEN_ID = "EMSS369"

Private Const CONST_COL_COUNT = 8

Private Const CONST_SEQUENCE = 0
Private Const CONST_PETROL_GRADE_ID = 1
Private Const CONST_PETROL_GRADE_GROUP = 2
Private Const CONST_PETROL_GRADE_CODE = 3
Private Const CONST_PETROL_GRADE_DESC = 4
Private Const CONST_UNIT_SHORT_NAME = 5
Private Const CONST_REC_QUANTITY = 6
Private Const CONST_PETROL_QUANTITY = 7

Private Const CONST_SERVICE_TYPE_A = "A"  'หน่วยบริการ
Private Const CONST_SERVICE_TYPE_B = "B"  'รถบริการ

Private Const CONST_TRANS_DOC_STATUS_O = "O"    'จัดทำเอกสาร
Private Const CONST_TRANS_DOC_STATUS_S = "S"    'ยืนยันการโอน
Private Const CONST_TRANS_DOC_STATUS_C = "C"    'รับโอนแล้ว
Private Const CONST_TRANS_DOC_STATUS_X = "X"    'ไม่อยู่ในช่วงการโอน

Private Const CONST_TRANS_TYPE_LOST = "L"
Private Const CONST_TRANS_TYPE_TRANSFER = "T"
Private Const CONST_TRANS_TYPE_LOST_DESC = "สูญไป"
Private Const CONST_TRANS_TYPE_TRANSFER_DESC = "โอน"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mScrMode As Enum_ScrMode

Private mPetrolControlID As String
Private mPetrolTransferID As String
Private mFromServiceType As String
Private mToServiceType As String
Private mFromCarID As String
Private mToCarID As String
Private mPetrolGradeID As String
Private mUnitShortName As String
Private mYearMonth As String
Private mDocNO As String
Private mDocSTATUS As String
Private mFlagProcessByUser As Boolean
Private mFlagPetrolGradeCodeOK As Boolean
Private mFlagUpdateDocStatus As Boolean
Private mServiceOptionEx As Boolean
Private mFlagShowDetail As Boolean
Private mDohNo As String
Private mMainPetrolControlID As String
Private mSubPetrolControlID As String
Private mFixedServiceType As String
Private mFixedCarID As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let PetrolControlID(id As String)
   mPetrolControlID = id
End Property

Public Property Let TransferPetrolControlID(id As String)
   mSubPetrolControlID = id
End Property

Public Property Let servicetype(sType As String)
   mFromServiceType = sType
   mFixedServiceType = sType
End Property

Public Property Let DohID(id As String)
   mFromCarID = id
   mFixedCarID = id
End Property

Public Property Let YearMonth(ym As String)
   mYearMonth = ym
End Property

Public Property Let DocNo(DOC_NO As String)
   mDocNO = DOC_NO
End Property

Public Property Let DohNo(pDohno As String)
   mDohNo = pDohno
End Property

Public Property Let ServiceOptionEx(flag As Boolean)
   mServiceOptionEx = flag
End Property

Public Property Let ShowDetail(flag As Boolean)
   mFlagShowDetail = flag
End Property

Public Property Let InitScreenMode(sMode As Enum_ScrMode)
   mScrMode = sMode
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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
    
    Me.tag = SCREEN_ID & "-" & gCurrBudgetType
    cmdAdd.tag = "ADD"
    cmdEdit.tag = "EDIT"
    cmdDelete.tag = "DELETE"
    cmdSearch.tag = "SEARCH"
    cmdDocNo.tag = "SEARCH"
    cmdPrint.tag = "PRINT"
    cmdApproveTrans.tag = "APPROVE"
    cmdCancelApproveTrans.tag = "CANCEL_APPROVE"
    cmdApproveRecByTrans.tag = "APPROVE-EX"
    cmdCancelApproveRecByTrans.tag = "CANCEL_APPROVE_EX"
    Call InitForm_Style(Me)
    
   Call InitGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty
   
   If mScrMode = Add Then
      mMainMode = Initial
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
      mMainMode = Add
      mSubMode = Ready
      
   ElseIf mFlagShowDetail Then
      mMainMode = Initial
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
      mMainMode = Ready
      mSubMode = Initial
   
   ElseIf mServiceOptionEx And mDocNO <> "" Then
      mMainMode = Initial
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
      mMainMode = Ready
      mSubMode = Initial
   Else
      mMainMode = Initial
      mSubMode = Initial
   End If
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS369 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MySeachClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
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

   Call ClearMainData
   
   mMainMode = Add
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

   mMainMode = Edit
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, " เอกสารโอนน้ำมันหล่อลื่น "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeletePetrolTransfer Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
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

Private Sub cmdUpdateDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mDocSTATUS = CONST_TRANS_DOC_STATUS_O Then
      mFlagUpdateDocStatus = True
      mMainMode = Edit
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
      Me.Enabled = True
      If mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
   ElseIf mDocSTATUS = CONST_TRANS_DOC_STATUS_S Then
      If MsgBox(GetMsg(Confirmation, "ยกเลิกยืนยันการโอน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   
      If Not CancelApprPetrolTransfer Then
         GoTo BEFORE_EXIT
      End If
      
      If Not GetPetrolTransfer Then
         GoTo BEFORE_EXIT
      End If
      
      mMainMode = Ready
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUpdateDoc2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mDocSTATUS = CONST_TRANS_DOC_STATUS_S Then
      mFlagUpdateDocStatus = True
      mMainMode = Edit
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
      Me.Enabled = True
      If mskDate(2).Enabled Then
         mskDate(2).SetFocus
      End If
   ElseIf mDocSTATUS = CONST_TRANS_DOC_STATUS_C Then
      If MsgBox(GetMsg(Confirmation, "ยกเลิกการรับโอนน้ำมัน"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
      
      If Not DeletePetrolTransRecByTrans Then
         GoTo BEFORE_EXIT
      End If

      If Not GetPetrolTransfer Then
         GoTo BEFORE_EXIT
      End If

      mMainMode = Ready
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateDoc2_Click")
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
   
   If Not mFlagUpdateDocStatus Then
      If Not ValidateMainData Then
         GoTo BEFORE_EXIT
      End If
      
      If mMainMode = Add Then
         If Not InsertPetrolTransfer Then
            GoTo BEFORE_EXIT
         End If
      ElseIf mMainMode = Edit Then
         If Not UpdatePetrolTransfer Then
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Not mServiceOptionEx Then
         If Not ValidateMaskedDate(mskDate(1), "วันที่โอน", True) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not ApprPetrolTransfer Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not ValidateMaskedDate(mskDate(2), "วันที่รับโอน", True) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not InsertPetrolTransRecByTrans Then
            GoTo BEFORE_EXIT
         End If
      End If
      
   End If
   
   mFlagUpdateDocStatus = False
   
   If Not GetPetrolTransfer Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mFlagUpdateDocStatus = False
   
   If mMainMode = Add Then
      Call ClearMainData
      mMainMode = Initial
      mSubMode = Initial
   ElseIf mMainMode = Edit Then
      If Not GetPetrolTransfer Then
         GoTo BEFORE_EXIT
      End If
      mMainMode = Ready
      mSubMode = Initial
   End If
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Me.Hide
   Call frmEMSS352.RefreshGrid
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MySeachClick
   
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

Private Sub cmdAddItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   
   mSubMode = Add
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddItem_Click")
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
   
   Dim i As Integer
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   i = grdData.row
   mCArray(i, CONST_PETROL_GRADE_ID) = mPetrolGradeID
   mCArray(i, CONST_PETROL_GRADE_CODE) = Trim$(txtPetrolGradeCode.Text)
   mCArray(i, CONST_PETROL_GRADE_DESC) = Trim$(txtPetrolGradeDesc.Text)
   mCArray(i, CONST_UNIT_SHORT_NAME) = mUnitShortName
   mCArray(i, CONST_REC_QUANTITY) = Format_Number(Trim$(txtRecQuantity.Text))
   mCArray(i, CONST_PETROL_QUANTITY) = Format_Number(Trim$(txtPetrolQuantity.Text))
   
   mCGridEx.RefreshRowIndex (i)
   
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

Private Sub cmdDeleteItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Integer
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการโอนน้ำมันหล่อลื่น "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.data(i, CONST_SEQUENCE) = i
      Next i
   End If
   
   mCGridEx.Rebind
   
   mSubMode = Ready
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim pData(CONST_COL_COUNT) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   pData(CONST_SEQUENCE) = str(grdData.ItemCount + 1)
   pData(CONST_PETROL_GRADE_ID) = mPetrolGradeID
   pData(CONST_PETROL_GRADE_GROUP) = Trim$(txtGroup.Text)
   pData(CONST_PETROL_GRADE_CODE) = Trim$(txtPetrolGradeCode.Text)
   pData(CONST_PETROL_GRADE_DESC) = Trim$(txtPetrolGradeDesc.Text)
   pData(CONST_UNIT_SHORT_NAME) = mUnitShortName
   pData(CONST_REC_QUANTITY) = Format_Number(Trim$(txtRecQuantity.Text))
   pData(CONST_PETROL_QUANTITY) = Format_Number(Trim$(txtPetrolQuantity.Text))
   
   mCArray.Add (pData)
   mCGridEx.Rebind
   
   grdData.row = mCArray.ItemCount
   
   Call ClearSubData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   mCGridEx.Rebind
   
   mSubMode = Ready
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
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

Private Sub cmdPetrolGrade_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS_307
   Dim i As Integer

   Set frm = New frmEMSS_307
   
   
   frm.ServiceOptionEx = True
   frm.PetrolControlID = mPetrolControlID
   frm.YearMonth = mYearMonth
   
   frm.show vbModal
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, CONST_PETROL_GRADE_CODE) = frm.PetrolGradeCode Then
         MsgBox GetMsg(Duplicate_Data, "ชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPetrolGradeCode.Enabled Then
            txtPetrolGradeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i
   mFlagProcessByUser = False
   txtPetrolGradeCode.Text = frm.PetrolGradeCode
   txtGroup.Text = frm.PetrolGradeGroup
   
   If Not GetPetrolGrade3 Then
      GoTo BEFORE_EXIT
   End If
   
   mFlagPetrolGradeCodeOK = True
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolGrade_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboToDesc_Click()
On Error GoTo ErrHandle

   If cboToDesc.listindex = -1 Then
       GoTo BEFORE_EXIT
   End If
   
   If cboToDesc.ItemData(cboToDesc.listindex) = 0 Then
      mToServiceType = CONST_SERVICE_TYPE_A
      mToCarID = ""
   Else
      mToServiceType = CONST_SERVICE_TYPE_B
      mToCarID = cboToDesc.ItemData(cboToDesc.listindex)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboToDesc_Change")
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
   
   mPetrolGradeID = mCArray(grdData.row, CONST_PETROL_GRADE_ID)
   txtPetrolGradeCode.Text = mCArray(grdData.row, CONST_PETROL_GRADE_CODE)
   txtPetrolGradeDesc.Text = mCArray(grdData.row, CONST_PETROL_GRADE_DESC)
   mUnitShortName = mCArray(grdData.row, CONST_UNIT_SHORT_NAME)
   txtRecQuantity.Text = Format_Number(mCArray(grdData.row, CONST_REC_QUANTITY))
   txtPetrolQuantity.Text = Format_Number(mCArray(grdData.row, CONST_PETROL_QUANTITY))
   txtGroup.Text = mCArray(grdData.row, CONST_PETROL_GRADE_GROUP)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData("DOC_NO")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or (mMainMode <> Initial And mMainMode <> Ready) Or mServiceOptionEx Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "การโอนเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
   End If
   
   mDocNO = Trim$(txtDocNo.Text)
   If Not GetPetrolTransfer Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_Change()
On Error GoTo ErrHandle

   If Not mFlagProcessByUser Or Not mFlagPetrolGradeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearSubData
   mFlagPetrolGradeCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   mFlagProcessByUser = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If KeyAscii <> vbKeyReturn Then
       GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, CONST_PETROL_GRADE_CODE) = Trim$(txtPetrolGradeCode.Text) Then
         MsgBox GetMsg(Duplicate_Data, "ชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPetrolGradeCode.Enabled Then
            txtPetrolGradeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If Not GetPetrolGrade3 Then
      Me.Enabled = True
      If txtPetrolGradeCode.Enabled Then
         txtPetrolGradeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mFlagPetrolGradeCodeOK = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
    
    Call ListLubricateCar
    
    If mFlagShowDetail Then
      txtDocNo.Text = mDocNO
      If Not GetPetrolTransfer Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mServiceOptionEx Then
      cboToDesc.listindex = -1
      If mDocNO <> "" Then
         txtDocNo.Text = mDocNO
         If Not GetPetrolTransfer Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   cmdDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   txtFromDesc.TabIndex = Index
   Index = Index + 1
   cboToDesc.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtPetrolGradeCode.TabIndex = Index
   Index = Index + 1
   cmdPetrolGrade.TabIndex = Index
   Index = Index + 1
   txtPetrolQuantity.TabIndex = Index
   Index = Index + 1
   cmdSaveItem.TabIndex = Index
   Index = Index + 1
   cmdCancelItem.TabIndex = Index
   Index = Index + 1
   cmdAddItem.TabIndex = Index
   Index = Index + 1
   cmdEditItem.TabIndex = Index
   Index = Index + 1
   cmdDeleteItem.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   cmdUpdateDoc.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDocNo.MaxLength = 20
   txtRemark.MaxLength = 250
   
   txtPetrolGradeCode.MaxLength = 80
   txtPetrolQuantity.InputStyle = ePetrol
   txtPetrolQuantity.MaxValue = 99999999999999.9

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub MySeachClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS370
   Set frm = New frmEMSS370
   
   If mServiceOptionEx Then          'จากรับน้ำมัน Tab2
      frm.serviceOption = "R"
      frm.Status = CONST_TRANS_DOC_STATUS_S
   Else    ' จากเพิ่มการรับโอน และ แสดงรายละเอียด (จัดทำ)  Tab5
      frm.serviceOption = "A"
   End If
   
   frm.servicetype = IIf(mServiceOptionEx, mFixedServiceType, mFromServiceType)
   frm.DohID = IIf(mServiceOptionEx, mFixedCarID, mFromCarID)
   frm.PetrolControlID = mPetrolControlID
   frm.show vbModal, Me
   
   If Not frm.Selected Then
       GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = frm.DocNo
   mDocNO = Trim$(txtDocNo.Text)
   mMainPetrolControlID = mPetrolControlID
   mSubPetrolControlID = frm.PetrolControlID
   
   If Not GetPetrolTransfer Then
      GoTo BEFORE_EXIT
   End If
   
   mPetrolControlID = mMainPetrolControlID
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่โอน", 2, jgexAlignRight)

   m_TotalWidth = 16

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Function ListLubricateCar() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim Index As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim mServiceType As String
   Dim mDohId As String
   Dim mDohNo As String
   Dim strToDesc As String
   

   ListLubricateCar = False
   
   strServiceName = "E3_LstLubricateCar"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "2") Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT"))
   
   cboToDesc.Clear
   Index = 0
   For i = 0 To lngRowCount - 1
      
      mServiceType = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TYPE", i)
      mDohNo = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", i)
      mDohId = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", i)
      strToDesc = DecodeToDesc(mServiceType, mDohNo)
            
      cboToDesc.AddItem strToDesc
      If mDohId <> "" Then
         cboToDesc.ItemData(Index) = mDohId
      Else
         cboToDesc.ItemData(Index) = 0
      End If
      Index = Index + 1
   Next i
   
'   cboToDesc.listindex = 0
   For i = 0 To cboToDesc.ListCount - 1
      If strToDesc = cboToDesc.List(i) Then
         cboToDesc.listindex = i
      End If
   Next i
   
   ListLubricateCar = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListLubricateCar")
   err.Raise gErrhandler.LastErrNo, "ListLubricateCar", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolGrade3() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim mServiceType As String
   Dim mDohId As String
   Dim mDohNo As String
   Dim strToDesc As String
   

   GetPetrolGrade3 = False
   
   strServiceName = "E3_GetPetrolGrade3"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", Trim$(txtPetrolGradeCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYearMonth) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   txtGroup.Text = SASDGetValue(gSASc, lngSout, "GROUP_SHORT_NAME")
   mPetrolGradeID = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_ID")
   txtPetrolGradeCode.Text = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_CODE")
   txtPetrolGradeDesc.Text = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_DESC")
   mUnitShortName = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   txtRecQuantity.Text = Format_Number(SASDGetValue(gSASc, lngSout, "REC_QUANTITY"))
   
   GetPetrolGrade3 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolGrade3")
   err.Raise gErrhandler.LastErrNo, "GetPetrolGrade3", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolTransfer() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim mServiceType As String
   Dim mDohId As String
   Dim mDohNo As String
   Dim strToDesc As String
   
   Dim pData() As String
   Dim cls As clsPipeData
   
   GetPetrolTransfer = False
   
   strServiceName = "E3_GetPetrolTransfer"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mDocNO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", IIf(mServiceOptionEx, mSubPetrolControlID, mPetrolControlID)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYearMonth) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_TRANSFER) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mPetrolTransferID = SASDGetValue(gSASc, lngSout, "PETROL_TRANSFER_ID")
   If Not mServiceOptionEx Then
      mPetrolControlID = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_ID")
   End If
   txtDocNo.Text = SASDGetValue(gSASc, lngSout, "DOC_NO")
   mskDate(0).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   If SASDGetValue(gSASc, lngSout, "TRANS_DATE") <> "" Then
      mskDate(1).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "TRANS_DATE"))
   End If
   If SASDGetValue(gSASc, lngSout, "REC_DATE") <> "" Then
      mskDate(2).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "REC_DATE"))
   End If

   mFromServiceType = SASDGetValue(gSASc, lngSout, "FROM_SERVICE_TYPE")
   mFromCarID = SASDGetValue(gSASc, lngSout, "FROM_CAR_ID")
   txtFromDesc.Text = DecodeToDesc(mFromServiceType, SASDGetValue(gSASc, lngSout, "FROM_DESC"))
   mToServiceType = SASDGetValue(gSASc, lngSout, "TO_SERVICE_TYPE")
   mToCarID = SASDGetValue(gSASc, lngSout, "TO_CAR_ID")
   
   strToDesc = DecodeToDesc(mToServiceType, SASDGetValue(gSASc, lngSout, "TO_DESC"))
   'Loop for Select
   For i = 0 To cboToDesc.ListCount - 1
      If strToDesc = cboToDesc.List(i) Then
         cboToDesc.listindex = i
      End If
   Next i
   
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_PETROL_GRADE_GROUP, "GROUP_SHORT_NAME")
      Call .SetValue(CONST_PETROL_GRADE_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PETROL_GRADE_DESC, "PETROL_GRADE_DESC")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_REC_QUANTITY, "REC_QUANTITY")
      Call .SetValue(CONST_PETROL_QUANTITY, "PETROL_QUANTITY")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_SEQUENCE) = str(i + 1)
         pData(CONST_PETROL_GRADE_ID) = .GetValue(CONST_PETROL_GRADE_ID)
         pData(CONST_PETROL_GRADE_GROUP) = .GetValue(CONST_PETROL_GRADE_GROUP)
         pData(CONST_PETROL_GRADE_CODE) = .GetValue(CONST_PETROL_GRADE_CODE)
         pData(CONST_PETROL_GRADE_DESC) = .GetValue(CONST_PETROL_GRADE_DESC)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_REC_QUANTITY) = Format_Number(.GetValue(CONST_REC_QUANTITY), 1, True)
         pData(CONST_PETROL_QUANTITY) = Format_Number(.GetValue(CONST_PETROL_QUANTITY), 1, True)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
      
      mCGridEx.Rebind
   End With
   
   txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   mFlagPetrolGradeCodeOK = True
   GetPetrolTransfer = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "GetPetrolTransfer", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   InsertPetrolTransfer = False
   
   strServiceName = "E3_InsPetrolTransfer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_SERVICE_TYPE", mFromServiceType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_CAR_ID", mFromCarID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_SERVICE_TYPE", mToServiceType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_CAR_ID", mToCarID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_TRANSFER) Then
      GoTo BEFORE_EXIT:
   End If

   RowCount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_GRADE_ID", mCArray(i, CONST_PETROL_GRADE_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_QUANTITY", Format_Number(mCArray(i, CONST_PETROL_QUANTITY), 1, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "RECORD_COUNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mPetrolTransferID = SASDGetValue(gSASc, lngSout, "PETROL_TRANSFER_ID")
   mDocNO = Trim$(txtDocNo.Text)
   
   InsertPetrolTransfer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolTransfer", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrolTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   UpdatePetrolTransfer = False
   
   strServiceName = "E3_UpdPetrolTransfer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANSFER_ID", mPetrolTransferID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_SERVICE_TYPE", mFromServiceType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_CAR_ID", mFromCarID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_SERVICE_TYPE", mToServiceType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_CAR_ID", mToCarID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_TRANSFER) Then
      GoTo BEFORE_EXIT:
   End If

   RowCount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_GRADE_ID", mCArray(i, CONST_PETROL_GRADE_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_QUANTITY", Format_Number(mCArray(i, CONST_PETROL_QUANTITY), 1, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "RECORD_COUNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNO = Trim$(txtDocNo.Text)
   
   UpdatePetrolTransfer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolTransfer", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceName As String
   
   DeletePetrolTransfer = False
   
   strServiceName = "E3_DelPetrolTransfer"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If

   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANSFER_ID", mPetrolTransferID) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If

   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolTransfer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolTransfer", gErrhandler.LastErrMsg
End Function

Private Function ApprPetrolTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   ApprPetrolTransfer = False
   
   strServiceName = "E3_ApprPetrolTransfer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANSFER_ID", mPetrolTransferID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ApprPetrolTransfer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprPetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "ApprPetrolTransfer", gErrhandler.LastErrMsg
End Function

Private Function CancelApprPetrolTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   CancelApprPetrolTransfer = False
   
   strServiceName = "E3_CancelApprPetrolTransfer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANSFER_ID", mPetrolTransferID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_TRANSFER) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If

   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelApprPetrolTransfer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprPetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "CancelApprPetrolTransfer", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolTransRecByTrans() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim lngRowCount As Long
   Dim lngColCount As Long

   InsertPetrolTransRecByTrans = False
   
   strServiceName = "E3_InsPetrolTransRecByTrans"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANSFER_ID", mPetrolTransferID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT:
   End If

   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertPetrolTransRecByTrans = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolTransRecByTrans")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolTransRecByTrans", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolTransRecByTrans() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim lngRowCount As Long
   Dim lngColCount As Long

   DeletePetrolTransRecByTrans = False
   
   strServiceName = "E3_DelPetrolTransRecByTrans"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANSFER_ID", mPetrolTransferID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If

   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolTransRecByTrans = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolTransRecByTrans")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolTransRecByTrans", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   'MainMode
   Select Case mMainMode
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         
         If mServiceOptionEx Then
            cmdAdd.Visible = False
         End If
         
         cmdUpdateDoc.Visible = False
         cmdUpdateDoc2.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         
         If mServiceOptionEx Then
            lblDocNo.ForeColor = CONST_TEXT_BLUE
         Else
            lblDocNo.ForeColor = CONST_TEXT_RED
         End If
      
         lblDate(0).ForeColor = CONST_TEXT_BLUE
         lblDate(1).ForeColor = CONST_TEXT_BLACK
         lblDate(2).ForeColor = CONST_TEXT_BLACK
         lblToDesc.ForeColor = CONST_TEXT_BLUE
         lblPetrolGrade.ForeColor = CONST_TEXT_BLUE
         lblPetrolQuantity.ForeColor = CONST_TEXT_BLUE
         
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         
         If Not mServiceOptionEx Then
            cmdUpdateDoc.Visible = True
            cmdUpdateDoc2.Enabled = False
            cmdUpdateDoc2.Visible = False
            If mDocSTATUS = CONST_TRANS_DOC_STATUS_O Then
               cmdUpdateDoc.Caption = "ยืนยันการโอน"
               cmdUpdateDoc.Enabled = cBoolTag(cmdApproveTrans.tag)
            ElseIf mDocSTATUS = CONST_TRANS_DOC_STATUS_S Then
               cmdUpdateDoc.Caption = "ยกเลิกยืนยันการโอน"
               cmdUpdateDoc.Enabled = cBoolTag(cmdCancelApproveTrans.tag)
            Else
               cmdUpdateDoc.Caption = "ยืนยันการโอน"
               cmdUpdateDoc.Enabled = False
            End If
         Else
            cmdUpdateDoc.Enabled = False
            cmdUpdateDoc.Visible = False
            cmdUpdateDoc2.Visible = True
            If mDocSTATUS = CONST_TRANS_DOC_STATUS_S Then
               cmdUpdateDoc2.Caption = "ยืนยันการรับโอน"
               cmdUpdateDoc2.Enabled = cBoolTag(cmdApproveRecByTrans.tag)
            ElseIf mDocSTATUS = CONST_TRANS_DOC_STATUS_C Then
               cmdUpdateDoc2.Caption = "ยกเลิกยืนยันการรับโอน"
               cmdUpdateDoc2.Enabled = cBoolTag(cmdCancelApproveRecByTrans.tag)
            Else
               cmdUpdateDoc2.Caption = "ยืนยันการรับโอน"
               cmdUpdateDoc2.Enabled = False
            End If
            
            cmdAdd.Visible = False
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdPrint.Visible = False
         End If
         
         cmdSave.Visible = False
         cmdCancel.Visible = False
         
         Select Case mDocSTATUS
            Case CONST_TRANS_DOC_STATUS_O
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            Case Else
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
         End Select
         
         
         If mServiceOptionEx Then
            lblDocNo.ForeColor = CONST_TEXT_BLUE
         Else
            lblDocNo.ForeColor = CONST_TEXT_RED
         End If
         
         lblDate(0).ForeColor = CONST_TEXT_BLUE
         lblDate(1).ForeColor = CONST_TEXT_BLACK
         lblDate(2).ForeColor = CONST_TEXT_BLACK
         lblToDesc.ForeColor = CONST_TEXT_BLUE
         lblPetrolGrade.ForeColor = CONST_TEXT_BLUE
         lblPetrolQuantity.ForeColor = CONST_TEXT_BLUE
         
      Case Add
         txtFromDesc.Text = DecodeToDesc(mFromServiceType, mDohNo)
         
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         cboToDesc.Enabled = True
         txtRemark.Enabled = True
         
         cmdUpdateDoc.Enabled = False
         cmdUpdateDoc.Visible = False
         cmdUpdateDoc2.Enabled = False
         cmdUpdateDoc2.Visible = False
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDate(0).ForeColor = CONST_TEXT_BLUE
         lblDate(1).ForeColor = CONST_TEXT_BLACK
         lblDate(2).ForeColor = CONST_TEXT_BLACK
         lblToDesc.ForeColor = CONST_TEXT_BLUE
         lblPetrolGrade.ForeColor = CONST_TEXT_BLUE
         lblPetrolQuantity.ForeColor = CONST_TEXT_BLUE
         
         Select Case mDocSTATUS
            Case CONST_TRANS_DOC_STATUS_O    'Allow Edit or Delete
               cmdEdit.Enabled = True
               cmdDelete.Enabled = True
                             
            Case CONST_TRANS_DOC_STATUS_S    'Allow Edit Sign Name Only, Not Allow Delete
               cmdEdit.Enabled = True
               cmdDelete.Enabled = False
               
            Case Else                                                                  'Not Allow Edit or Delete
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
         End Select
         
      Case Edit
         
         Select Case mDocSTATUS
            Case CONST_TRANS_DOC_STATUS_O
               txtDocNo.Enabled = True
               mskDate(0).Enabled = True
               mskDate(1).Enabled = True
               mskDate(2).Enabled = True
               cboToDesc.Enabled = True
               txtRemark.Enabled = True
               
            Case CONST_TRANS_DOC_STATUS_S
               txtDocNo.Enabled = False
               mskDate(0).Enabled = False
               mskDate(1).Enabled = False
               mskDate(2).Enabled = False
               cboToDesc.Enabled = False
               txtRemark.Enabled = False
               
               mSubMode = Initial
               
            Case Else
               txtDocNo.Enabled = False
               mskDate(0).Enabled = False
               mskDate(1).Enabled = False
               mskDate(2).Enabled = False
               cboToDesc.Enabled = False
               txtRemark.Enabled = False
               
               mSubMode = Initial
               
         End Select
         
         If Not mFlagUpdateDocStatus Then
            txtDocNo.Enabled = True
            cmdDocNo.Enabled = False
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            cboToDesc.Enabled = True
            txtRemark.Enabled = True
            
            cmdUpdateDoc.Enabled = False
            cmdUpdateDoc.Visible = False
            cmdUpdateDoc2.Enabled = False
            cmdUpdateDoc2.Visible = False
            
            lblDocNo.ForeColor = CONST_TEXT_RED
            lblDate(0).ForeColor = CONST_TEXT_BLUE
            lblDate(1).ForeColor = CONST_TEXT_BLACK
            lblDate(2).ForeColor = CONST_TEXT_BLACK
            lblToDesc.ForeColor = CONST_TEXT_BLUE
            lblPetrolGrade.ForeColor = CONST_TEXT_BLUE
            lblPetrolQuantity.ForeColor = CONST_TEXT_BLUE

         Else
            txtDocNo.Enabled = False
            cmdDocNo.Enabled = False
            mskDate(0).Enabled = False
            cmdDate(0).Enabled = False
            cboToDesc.Enabled = False
            txtRemark.Enabled = False
            
            cmdEdit.Visible = False
            cmdUpdateDoc.Enabled = False
            cmdUpdateDoc2.Enabled = False
            
            lblDocNo.ForeColor = CONST_TEXT_BLACK
            lblDate(0).ForeColor = CONST_TEXT_BLACK
            lblToDesc.ForeColor = CONST_TEXT_BLACK
            lblPetrolGrade.ForeColor = CONST_TEXT_BLACK
            lblPetrolQuantity.ForeColor = CONST_TEXT_BLACK
            
            If Not mServiceOptionEx Then
               mskDate(1).Enabled = True
               cmdDate(1).Enabled = True
               mskDate(2).Enabled = False
               cmdDate(2).Enabled = False
               lblDate(1).ForeColor = CONST_TEXT_BLUE
               lblDate(2).ForeColor = CONST_TEXT_BLACK
            Else
               mskDate(1).Enabled = False
               cmdDate(1).Enabled = False
               mskDate(2).Enabled = True
               cmdDate(2).Enabled = True
               lblDate(1).ForeColor = CONST_TEXT_BLACK
               lblDate(2).ForeColor = CONST_TEXT_BLUE
            End If
         End If
         
   End Select
   
   'SubMode
   Select Case mSubMode
      Case Initial
         grdData.Enabled = True
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         txtPetrolGradeCode.Enabled = False
         cmdPetrolGrade.Enabled = False
         txtPetrolQuantity.Enabled = False
         
      Case Ready
         grdData.Enabled = True
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = True
         cmdDeleteItem.Visible = True
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         If mCArray.ItemCount > 0 Then
            txtPetrolGradeCode.Enabled = True
            cmdPetrolGrade.Enabled = True
            txtPetrolQuantity.Enabled = True
            
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = True
            cmdDeleteItem.Enabled = True
         Else
            txtPetrolGradeCode.Enabled = False
            cmdPetrolGrade.Enabled = False
            txtPetrolQuantity.Enabled = False
            
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Enabled = False
         End If
      
      Case Add
         grdData.Enabled = False
         
         cmdAddItem.Visible = True
         cmdAddItem.Enabled = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = True
         cmdSaveItem.Enabled = True
         cmdCancelItem.Visible = True
         cmdCancelItem.Enabled = True
         
         txtPetrolGradeCode.Enabled = True
         cmdPetrolGrade.Enabled = True
         txtPetrolQuantity.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle

   ValidateMainData = False
   
  If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "การโอนเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่โอน", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่รับโอน", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If cboToDesc.listindex = -1 Then
      MsgBox GetMsg(Missing_Data, "ถึง(หน่วยบริการ/รถบริการ)"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboToDesc.Enabled Then
         cboToDesc.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf mFromServiceType = CONST_SERVICE_TYPE_A And mToServiceType = CONST_SERVICE_TYPE_A Then
      MsgBox GetMsg(Invalid_Data, "หน่วยบริการหรือรถบริการ", " ไม่สามารถโอนน้ำมันไปยังหน่วยบริการเดียวกันได้"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboToDesc.Enabled Then
         cboToDesc.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf mFromServiceType = CONST_SERVICE_TYPE_B And mToServiceType = CONST_SERVICE_TYPE_B Then
      If mFromCarID = mToCarID Then
         MsgBox GetMsg(Invalid_Data, "หน่วยบริการหรือรถบริการ", " ไม่สามารถโอนน้ำมันไปยังรถบริการคันเดียวกันได้"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboToDesc.Enabled Then
            cboToDesc.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Missing_Data, "รายการโอนน้ำมันหล่อลื่น"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cmdAddItem.Enabled Then
         cmdAddItem.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   ValidateSubData = False
   
   
   If Len(Trim$(mPetrolGradeID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolGradeCode.Enabled Then
         txtPetrolGradeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPetrolQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolQuantity.Enabled Then
         txtPetrolQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Trim$(txtPetrolQuantity.Text)) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่โอน", " (จำนวนที่โอนต้องมากกว่า 0)"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolQuantity.Enabled Then
         txtPetrolQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Format_Number(Trim$(txtPetrolQuantity.Text), , False)) > CDbl(Format_Number(Trim$(txtRecQuantity.Text), , False)) Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่โอน", " (จำนวนที่โอนต้องไม่มากกว่ายอดคงเหลือ)"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolQuantity.Enabled Then
         txtPetrolQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateSubData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name) Then
      Me.Enabled = True
      If obj.Enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function

Private Sub ClearMainData(Optional clearOption As String = "")
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If clearOption = "" Then
            obj.Text = ""
         Else
            If clearOption = "DOC_NO" Then
               If obj.name <> "txtDocNo" Then
                  obj.Text = ""
               End If
            End If
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next
   
   mDocSTATUS = ""
   lblDocStatus.Caption = "สถานะ -"
   
   mCArray.Clear
   mCGridEx.Rebind

   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle

   mPetrolGradeID = ""
   txtPetrolGradeCode.Text = ""
   txtPetrolGradeDesc.Text = ""
   txtRecQuantity.Text = ""
   txtPetrolQuantity.Text = ""
   txtGroup.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function DecodeToDesc(ByVal pServiceType As String, Optional ByVal pDohno As String) As String
On Error GoTo ErrHandle

   If pServiceType = CONST_SERVICE_TYPE_A Then
      DecodeToDesc = "หน่วยบริการประจำหน่วยงาน" & " " & gUser.Org_Code & "-" & gUser.Org_SubCode
   ElseIf pServiceType = CONST_SERVICE_TYPE_B Then
      DecodeToDesc = "รถบริการหล่อลื่น" & " " & Format_Machine(pDohno)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeToDesc")
   err.Raise gErrhandler.LastErrNo, "DecodeToDesc", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle
   
   Select Case Status
      Case CONST_TRANS_DOC_STATUS_O
         DecodeDocStatus = "จัดทำเอกสาร"
      Case CONST_TRANS_DOC_STATUS_S
         DecodeDocStatus = "ยืนยันการโอน"
      Case CONST_TRANS_DOC_STATUS_C
         DecodeDocStatus = "รับโอนแล้ว"
      Case CONST_TRANS_DOC_STATUS_X
         DecodeDocStatus = "ไม่อยู่ในช่วงการโอน"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

