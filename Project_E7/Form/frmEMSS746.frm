VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS746 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS746.frx":0000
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
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยืนยันการรับ"
      Height          =   300
      Index           =   0
      Left            =   4680
      TabIndex        =   57
      Top             =   6600
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   45
      TabIndex        =   6
      Top             =   0
      Width           =   11655
      Begin EMS.SmartTextBox txtUpdateDatetime 
         Height          =   315
         Left            =   9210
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   6060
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
      Begin EMS.SmartTextBox txtUpdateUser 
         Height          =   315
         Left            =   6450
         TabIndex        =   9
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
      Begin EMS.SmartTextBox txtCreateDatetime 
         Height          =   315
         Left            =   3330
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   6060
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   720
         TabIndex        =   11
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
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   1365
         Left            =   90
         TabIndex        =   7
         Top             =   210
         Width           =   11415
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3600
            Style           =   1  'Graphical
            TabIndex        =   114
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6090
            Style           =   1  'Graphical
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdRepairReq 
            Caption         =   "..."
            Height          =   300
            Left            =   3600
            Style           =   1  'Graphical
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   960
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   11070
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8310
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdFromOrg 
            Caption         =   "..."
            Height          =   300
            Left            =   2430
            Style           =   1  'Graphical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   570
            Width           =   315
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   4920
            TabIndex        =   20
            Top             =   960
            Width           =   6465
            _ExtentX        =   11404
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7140
            TabIndex        =   23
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
            Left            =   9900
            TabIndex        =   25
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1680
            TabIndex        =   39
            Top             =   180
            Width           =   1905
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtFromOrgName 
            Height          =   315
            Left            =   2790
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   570
            Width           =   2835
            _ExtentX        =   5001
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
         Begin MSMask.MaskEdBox mskFromOrgCode 
            Height          =   285
            Left            =   1680
            TabIndex        =   42
            Top             =   585
            Width           =   750
            _ExtentX        =   1323
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRepairReqDocNo 
            Height          =   315
            Left            =   1680
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   960
            Width           =   1905
            _ExtentX        =   3360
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4920
            TabIndex        =   51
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
         Begin EMS.SmartTextBox txtToOrgName 
            Height          =   315
            Left            =   7500
            TabIndex        =   109
            TabStop         =   0   'False
            Top             =   570
            Width           =   3885
            _ExtentX        =   6853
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
         Begin VB.Label lblToOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลที่รับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5835
            TabIndex        =   110
            Top             =   600
            Width           =   1560
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4035
            TabIndex        =   52
            Top             =   210
            Width           =   840
         End
         Begin VB.Label lblRepairReq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิง พ.6-01 เลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   255
            TabIndex        =   44
            Top             =   990
            Width           =   1320
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบโอนย้ายเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   450
            TabIndex        =   40
            Top             =   210
            Width           =   1125
         End
         Begin VB.Label lblPayDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จ่ายโรงงาน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8760
            TabIndex        =   19
            Top             =   210
            Width           =   1095
         End
         Begin VB.Label lblRecDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6585
            TabIndex        =   18
            Top             =   210
            Width           =   510
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4140
            TabIndex        =   17
            Top             =   990
            Width           =   675
         End
         Begin VB.Label lblFromOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลที่ส่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   15
            TabIndex        =   16
            Top             =   600
            Width           =   1530
         End
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   120
         TabIndex        =   108
         TabStop         =   0   'False
         Top             =   1710
         Width           =   4245
         _ExtentX        =   7488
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3945
         Index           =   0
         Left            =   120
         TabIndex        =   26
         Top             =   2070
         Width           =   11415
         Begin VB.ComboBox cboRecType 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   53
            Top             =   2400
            Width           =   2895
         End
         Begin VB.CommandButton cmdPart 
            Caption         =   "..."
            Height          =   300
            Left            =   2685
            Style           =   1  'Graphical
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   3120
            Width           =   315
         End
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   300
            Left            =   2680
            Style           =   1  'Graphical
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   2767
            Width           =   315
         End
         Begin VB.CommandButton cmdAddItem 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   29
            Top             =   2490
            Width           =   1245
         End
         Begin VB.CommandButton cmdEditItem 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   28
            Top             =   2850
            Width           =   1245
         End
         Begin VB.CommandButton cmdDeleteItem 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   27
            Top             =   3210
            Width           =   1245
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2235
            Left            =   120
            TabIndex        =   31
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   3942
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
            Column(1)       =   "frmEMSS746.frx":0005
            Column(2)       =   "frmEMSS746.frx":00CD
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS746.frx":0171
            FormatStyle(2)  =   "frmEMSS746.frx":0251
            FormatStyle(3)  =   "frmEMSS746.frx":03AD
            FormatStyle(4)  =   "frmEMSS746.frx":045D
            FormatStyle(5)  =   "frmEMSS746.frx":0511
            FormatStyle(6)  =   "frmEMSS746.frx":05E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS746.frx":06A1
         End
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1440
            TabIndex        =   32
            Top             =   2760
            Width           =   1215
            _ExtentX        =   2143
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
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   1440
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   3480
            Width           =   1215
            _ExtentX        =   2143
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   3030
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2760
            Width           =   6405
            _ExtentX        =   11298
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   3330
            TabIndex        =   35
            Top             =   3480
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1440
            TabIndex        =   47
            Top             =   3120
            Width           =   1215
            _ExtentX        =   2143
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
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   3030
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   3120
            Width           =   6405
            _ExtentX        =   11298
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
         Begin EMS.SmartTextBox txtPartTypeCode 
            Height          =   315
            Left            =   4200
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   2400
            Width           =   615
            _ExtentX        =   1085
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
         Begin EMS.SmartTextBox txtPartTypeName 
            Height          =   315
            Left            =   4860
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   2400
            Width           =   4575
            _ExtentX        =   8070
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
         Begin VB.CommandButton cmdSaveItem 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   111
            Top             =   2850
            Width           =   1245
         End
         Begin VB.CommandButton cmdCancelItem 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   112
            Top             =   3210
            Width           =   1245
         End
         Begin EMS.SmartTextBox txtPartRemark 
            Height          =   315
            Left            =   5820
            TabIndex        =   117
            Top             =   3480
            Width           =   3615
            _ExtentX        =   6376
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
         Begin VB.Label lblPartRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5040
            TabIndex        =   118
            Top             =   3480
            Width           =   675
         End
         Begin VB.Label lblPartType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3540
            TabIndex        =   56
            Top             =   2400
            Width           =   555
         End
         Begin VB.Label lblPart 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   375
            TabIndex        =   49
            Top             =   3120
            Width           =   960
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2760
            TabIndex        =   38
            Top             =   3480
            Width           =   495
         End
         Begin VB.Label lblMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   750
            TabIndex        =   37
            Top             =   2760
            Width           =   585
         End
         Begin VB.Label lblUnitName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   195
            Left            =   690
            TabIndex        =   36
            Top             =   3480
            Width           =   645
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3945
         Index           =   1
         Left            =   120
         TabIndex        =   58
         Top             =   2070
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   9
            Left            =   9885
            Picture         =   "frmEMSS746.frx":0879
            Style           =   1  'Graphical
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   2250
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   8
            Left            =   9855
            Picture         =   "frmEMSS746.frx":0F79
            Style           =   1  'Graphical
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   1065
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   2085
            Picture         =   "frmEMSS746.frx":1679
            Style           =   1  'Graphical
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   3390
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   2085
            Picture         =   "frmEMSS746.frx":1D79
            Style           =   1  'Graphical
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   2220
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   2085
            Picture         =   "frmEMSS746.frx":2479
            Style           =   1  'Graphical
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   1065
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   5805
            Picture         =   "frmEMSS746.frx":2B79
            Style           =   1  'Graphical
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   2250
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   5835
            Picture         =   "frmEMSS746.frx":3279
            Style           =   1  'Graphical
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   1065
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   990
            TabIndex        =   66
            Top             =   1065
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAuditPosition 
            Height          =   315
            Left            =   990
            TabIndex        =   67
            Top             =   705
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtAccPosition 
            Height          =   315
            Left            =   990
            TabIndex        =   68
            Top             =   1860
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   4
            Left            =   990
            TabIndex        =   69
            Top             =   2220
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSenderPosition 
            Height          =   315
            Left            =   990
            TabIndex        =   70
            Top             =   3030
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   5
            Left            =   990
            TabIndex        =   71
            Top             =   3390
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprPosition 
            Height          =   315
            Left            =   8760
            TabIndex        =   72
            Top             =   690
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   8
            Left            =   8760
            TabIndex        =   73
            Top             =   1065
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtHeadOffPosition 
            Height          =   315
            Left            =   8775
            TabIndex        =   74
            Top             =   1890
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   9
            Left            =   8775
            TabIndex        =   75
            Top             =   2250
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboAuditName 
            Height          =   315
            Left            =   990
            TabIndex        =   76
            Top             =   360
            Width           =   2500
            _ExtentX        =   4419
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
         Begin EMS.ComboSelect cboAccName 
            Height          =   315
            Left            =   990
            TabIndex        =   77
            Top             =   1500
            Width           =   2500
            _ExtentX        =   4419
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
         Begin EMS.ComboSelect cboSenderName 
            Height          =   315
            Left            =   990
            TabIndex        =   78
            Top             =   2670
            Width           =   2500
            _ExtentX        =   4419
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
         Begin EMS.ComboSelect cboApprName 
            Height          =   315
            Left            =   8730
            TabIndex        =   79
            Top             =   360
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.ComboSelect cboHeadOffName 
            Height          =   315
            Left            =   8760
            TabIndex        =   80
            Top             =   1530
            Width           =   2505
            _ExtentX        =   4419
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   6
            Left            =   4740
            TabIndex        =   81
            Top             =   1065
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtStorePosition 
            Height          =   315
            Left            =   4740
            TabIndex        =   82
            Top             =   705
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtHeadStorePosition 
            Height          =   315
            Left            =   4710
            TabIndex        =   83
            Top             =   1890
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   7
            Left            =   4710
            TabIndex        =   84
            Top             =   2250
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboStoreName 
            Height          =   315
            Left            =   4740
            TabIndex        =   85
            Top             =   360
            Width           =   2500
            _ExtentX        =   4419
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
         Begin EMS.ComboSelect cboHeadStoreName 
            Height          =   315
            Left            =   4710
            TabIndex        =   86
            Top             =   1530
            Width           =   2500
            _ExtentX        =   4419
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
         Begin VB.Label lblHeadOffDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8400
            TabIndex        =   107
            Top             =   2250
            Width           =   315
         End
         Begin VB.Label lblHeadOffPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8115
            TabIndex        =   106
            Top             =   1890
            Width           =   600
         End
         Begin VB.Label lblHeadOff 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้า ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   7410
            TabIndex        =   105
            Top             =   1485
            Width           =   1305
         End
         Begin VB.Label lblAppr 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8130
            TabIndex        =   104
            Top             =   375
            Width           =   525
         End
         Begin VB.Label lblApprPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8100
            TabIndex        =   103
            Top             =   705
            Width           =   600
         End
         Begin VB.Label lblApprDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8385
            TabIndex        =   102
            Top             =   1065
            Width           =   315
         End
         Begin VB.Label lblSender 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   375
            TabIndex        =   101
            Top             =   2670
            Width           =   570
         End
         Begin VB.Label lblSenderPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   100
            Top             =   3030
            Width           =   600
         End
         Begin VB.Label lblSendDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   99
            Top             =   3390
            Width           =   315
         End
         Begin VB.Label lblAcc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   60
            TabIndex        =   98
            Top             =   1545
            Width           =   885
         End
         Begin VB.Label lblAccPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   97
            Top             =   1860
            Width           =   600
         End
         Begin VB.Label lblAccDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   96
            Top             =   2220
            Width           =   315
         End
         Begin VB.Label lblAuditDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   95
            Top             =   1065
            Width           =   315
         End
         Begin VB.Label lblAuditPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   94
            Top             =   705
            Width           =   600
         End
         Begin VB.Label lblAudit 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   165
            TabIndex        =   93
            Top             =   375
            Width           =   780
         End
         Begin VB.Label lblHeadStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3810
            TabIndex        =   92
            Top             =   1545
            Width           =   810
         End
         Begin VB.Label lblHeadStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4050
            TabIndex        =   91
            Top             =   1890
            Width           =   600
         End
         Begin VB.Label lblHeadStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4335
            TabIndex        =   90
            Top             =   2250
            Width           =   315
         End
         Begin VB.Label lblStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4335
            TabIndex        =   89
            Top             =   1065
            Width           =   315
         End
         Begin VB.Label lblStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4050
            TabIndex        =   88
            Top             =   705
            Width           =   600
         End
         Begin VB.Label lblStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3720
            TabIndex        =   87
            Top             =   375
            Width           =   960
         End
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6720
         TabIndex        =   115
         Top             =   1740
         Width           =   555
      End
      Begin VB.Label lblUpdateUser 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5700
         TabIndex        =   15
         Top             =   6060
         Width           =   675
      End
      Begin VB.Label lblUpdateDatetime 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8220
         TabIndex        =   14
         Top             =   6060
         Width           =   885
      End
      Begin VB.Label lblCreateDatetime 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2550
         TabIndex        =   13
         Top             =   6060
         Width           =   645
      End
      Begin VB.Label lblCreateUser 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   180
         TabIndex        =   12
         Top             =   6060
         Width           =   435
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
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   5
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
      Left            =   9330
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   113
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยกเลิกการรับ"
      Height          =   300
      Index           =   1
      Left            =   4680
      TabIndex        =   116
      Top             =   6600
      Width           =   1300
   End
End
Attribute VB_Name = "frmEMSS746"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS746"
Private Const FORM_TITLE = "การรับ Component เพื่อซ่อม"
Private Const SCREEN_ID = "EMSS746"

Private Const CONST_COL_COUNT = 19

Private Const CONST_SEQUENCE = 0
Private Const CONST_PART_CODE = 1
Private Const CONST_PART_NAME = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_PART_TYPE_NAME = 4
Private Const CONST_QUANTITY = 5
Private Const CONST_UNIT_SHORT_NAME = 6
Private Const CONST_REC_TYPE_DESC = 7
Private Const CONST_TRANS_ID = 8
Private Const CONST_TRANS_ORDER_N = 9
Private Const CONST_PART_ID = 10
Private Const CONST_MAKE_ID = 11
Private Const CONST_MAKE_CODE = 12
Private Const CONST_UNIT_ID = 13
Private Const CONST_UNIT_CODE = 14
Private Const CONST_PRICE = 15
Private Const CONST_REC_TYPE = 16
Private Const CONST_PART_TYPE_CODE = 17
Private Const CONST_PART_REMARK = 18

Private Const CONST_D_DOC_DATE = 0
Private Const CONST_D_REC_DATE = 1
Private Const CONST_D_PAY_DATE = 2
Private Const CONST_D_AUDIT_DATE = 3
Private Const CONST_D_ACC_DATE = 4
Private Const CONST_D_SENDER_DATE = 5
Private Const CONST_D_STORE_DATE = 6
Private Const CONST_D_HEAD_STORE_DATE = 7
Private Const CONST_D_APPR_DATE = 8
Private Const CONST_D_HEAD_OFF_DATE = 9

Private Const CONST_TRANS_DOC_STATUS_OPEN = "O"
Private Const CONST_TRANS_DOC_STATUS_YES = "Y"
Private Const CONST_TRANS_DOC_STATUS_NO = "N"
Private Const CONST_TRANS_DOC_STATUS_DESC_OPEN = "จัดทำเอกสาร"
Private Const CONST_TRANS_DOC_STATUS_DESC_YES = "รับโอนแล้ว"
Private Const CONST_TRANS_DOC_STATUS_DESC_NO = "ยังไม่รับโอน"

Private Const CONST_REC_TYPE_D = "D"
Private Const CONST_REC_TYPE_R = "R"
Private Const CONST_REC_TYPE_DESC_D = "เก็บเป็นซากอะไหล่ เพื่อรอจำหน่าย"
Private Const CONST_REC_TYPE_DESC_R = "ส่งให้ช่างทำการซ่อม"

Private Const CONST_TRANS_TYPE_COMPONENT = "C"   'Component เพื่อซ่อม
 
Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode

Private mDocNo As String
Private mFlagEditForApprove As Boolean
Private mFlagProcessByUser As Boolean
Private mFlagMakeCodeOK As Boolean
Private mFlagPartCodeOK As Boolean
Private mMakeID As String
Private mPartID As String
Private mRepairReqID As String
Private mTransID As String
Private mFromOrgID As String
Private mToOrgID As String
Private mStatus As String

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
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
   Call mLock.Init(Me)
   
   Me.tag = SCREEN_ID & "-" & gCurrBudgetType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdUpdateStatus(0).tag = "APPROVE"
   cmdUpdateStatus(1).tag = "CANCEL-APPROVE"
   Call InitForm_Style(Me)
   
   Call InitGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty

   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS746 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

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
   
   mFlagEditForApprove = False
   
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

   If MsgBox(GetMsg(Delete_Data_Confirm, "เอกสารการรับ Component เพื่อซ่อม"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteTransComp Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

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

Private Sub cmdUpdateStatus_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mStatus
      Case CONST_TRANS_DOC_STATUS_OPEN
         mFlagEditForApprove = True
         
         mMainMode = Edit
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
         If mskDate(CONST_D_REC_DATE).Enabled Then
            mskDate(CONST_D_REC_DATE).SetFocus
         End If
         
      Case CONST_TRANS_DOC_STATUS_YES
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการรับ "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CancelTransComp Then
            GoTo BEFORE_EXIT
         End If
         
        If Not GetTransComp Then
         GoTo BEFORE_EXIT
        End If
        
        mMainMode = Ready
        mSubMode = Initial
        Call SetMode(Me, mMainMode)
        Call SetLocalMode
         
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateStatus_Click")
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

   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mMainMode
      Case Add
         If Not InsertTransComp Then
            GoTo BEFORE_EXIT
         End If
         
      Case Edit
         If Not mFlagEditForApprove Then
            If Not UpdateTransComp Then
               GoTo BEFORE_EXIT
            End If
            
         Else
            If Not ApproveTransComp Then
               GoTo BEFORE_EXIT
            End If
            
            mFlagEditForApprove = False
         End If
   End Select

   If Not GetTransComp Then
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
   
   Select Case mMainMode
      Case Add
         Call ClearMainData
         mMainMode = Initial
         
      Case Edit
         Call ClearMainData("txtDocNO")
         
         If Not GetTransComp Then
            GoTo BEFORE_EXIT
         End If
         mMainMode = Ready
         
   End Select
   
   mSubMode = Initial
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
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdData.row, CONST_PART_CODE) = txtPartCode.Text
   mCArray(grdData.row, CONST_PART_NAME) = txtPartName.Text
   mCArray(grdData.row, CONST_MAKE_NAME) = txtMakeName.Text
   mCArray(grdData.row, CONST_PART_TYPE_NAME) = txtPartTypeName.Text
   mCArray(grdData.row, CONST_QUANTITY) = txtQuantity.Text
   mCArray(grdData.row, CONST_UNIT_SHORT_NAME) = txtUnitName.Text
   mCArray(grdData.row, CONST_REC_TYPE_DESC) = cboRecType.Text
   mCArray(grdData.row, CONST_TRANS_ID) = ""
   mCArray(grdData.row, CONST_PART_ID) = mPartID
   mCArray(grdData.row, CONST_MAKE_ID) = mMakeID
   mCArray(grdData.row, CONST_MAKE_CODE) = txtMakeCode.Text
   mCArray(grdData.row, CONST_UNIT_ID) = ""
   mCArray(grdData.row, CONST_UNIT_CODE) = ""
   mCArray(grdData.row, CONST_PRICE) = ""
   mCArray(grdData.row, CONST_REC_TYPE) = EncodeRecType(cboRecType.listindex)
   mCArray(grdData.row, CONST_PART_TYPE_CODE) = txtPartTypeCode.Text
   mCArray(grdData.row, CONST_PART_REMARK) = txtPartRemark.Text
   
   mCGridEx.RefreshRowIndex (grdData.row)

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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการพัสดุ "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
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
   
   pData(CONST_SEQUENCE) = mCArray.ItemCount + 1
   pData(CONST_PART_CODE) = txtPartCode.Text
   pData(CONST_PART_NAME) = txtPartName.Text
   pData(CONST_MAKE_NAME) = txtMakeName.Text
   pData(CONST_PART_TYPE_NAME) = txtPartTypeName.Text
   pData(CONST_QUANTITY) = txtQuantity.Text
   pData(CONST_UNIT_SHORT_NAME) = txtUnitName.Text
   pData(CONST_REC_TYPE_DESC) = cboRecType.Text
   pData(CONST_TRANS_ID) = ""
   pData(CONST_TRANS_ORDER_N) = ""
   pData(CONST_PART_ID) = mPartID
   pData(CONST_MAKE_ID) = mMakeID
   pData(CONST_MAKE_CODE) = txtMakeCode.Text
   pData(CONST_UNIT_ID) = ""
   pData(CONST_UNIT_CODE) = ""
   pData(CONST_PRICE) = ""
   pData(CONST_REC_TYPE) = EncodeRecType(cboRecType.listindex)
   pData(CONST_PART_TYPE_CODE) = txtPartTypeCode.Text
   pData(CONST_PART_REMARK) = txtPartRemark.Text
   
   mCArray.Add (pData)
   mCGridEx.Rebind
   
   Call ClearSubData
   Me.Enabled = True
   If txtMakeCode.Enabled Then
      txtMakeCode.SetFocus
   End If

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
   
   If mCArray.ItemCount > 0 Then
      grdData.row = mCArray.ItemCount
   End If
   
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

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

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

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS851
   Dim clsMake As clsMake
   
   Set frm = New frmEMSS851
   
   frm.show vbModal, Me
   
   If Not frm.gConfirm Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsMake = frm.gClsMake
   txtMakeCode.Text = clsMake.MakeCode
   txtMakeName.Text = clsMake.MakeName
   mMakeID = clsMake.MakeID
   
   mFlagMakeCodeOK = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS721
   Dim clsInventory As clsInventory
   
   Set frm = New frmEMSS721
   
   If mMakeID <> "" Then
      frm.lMAKE_CODE = txtMakeCode.Text
   End If
   
   Select Case EncodeRecType(cboRecType.listindex)
      Case CONST_REC_TYPE_D
         frm.PartTypeCode = "11"
      Case CONST_REC_TYPE_R
         frm.PartTypeCode = "12"
   End Select
   
   frm.show vbModal, Me
   
   If Not frm.Choose Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsInventory = frm.gClsInventory
   txtMakeCode.Text = clsInventory.MakeCode
   txtMakeName.Text = clsInventory.MakeName
   mMakeID = clsInventory.MakeID
   txtPartCode.Text = clsInventory.PartCode
   txtPartName.Text = clsInventory.PartName
   mPartID = clsInventory.PartID
   txtPartTypeCode.Text = clsInventory.PartTypeCode
   txtPartTypeName.Text = clsInventory.PartTypeName
   txtUnitName.Text = clsInventory.UnitName
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(index))
   
   Me.Enabled = True
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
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

Private Sub cmdFromOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS815
   
   Set frm = New frmEMSS815
   frm.show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   mskFromOrgCode.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
   txtFromOrgName.Text = frm.gOrg_Name
   mFromOrgID = frm.gORG_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRepairReq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS421s
   
   If mFromOrgID = "" Then
      MsgBox GetMsg(Missing_Data, lblFromOrg.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskFromOrgCode.Enabled Then
         mskFromOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmEMSS421s
   frm.Org_ID = mFromOrgID
   frm.show vbModal
   
   If Not frm.gConfirm Then
      mRepairReqID = ""
      txtRepairReqDocNo.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   mRepairReqID = frm.REPAIR_REQ_ID
   txtRepairReqDocNo.Text = frm.DOC_NO

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRepairReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub SmartTab_Click(index As Integer)
On Error GoTo ErrHandle
   
   Select Case index
      Case 0
         fraTab(0).Visible = True
         fraTab(1).Visible = False
      Case 1
         fraTab(0).Visible = False
         fraTab(1).Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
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
   
   Call ClearMainData("txtDocNo")
   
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

   If KeyAscii <> vbKeyReturn Or (mMainMode <> Initial And mMainMode <> Ready) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ใบโอนย้ายเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
   End If
   
   mDocNo = Trim$(txtDocNo.Text)
   
   If Not GetTransComp Then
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

Private Sub mskFromOrgCode_Change()
On Error GoTo ErrHandle
   
   mFromOrgID = ""
   txtFromOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskFromOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskFromOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskFromOrgCode, True, lblFromOrg.Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not getOrg(OrgCode, OrgSubCode, mFromOrgID, OrgName, mskFromOrgCode.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   txtFromOrgName.Text = OrgName
   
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

Private Sub cboRecType_Click()
On Error GoTo ErrHandle
   
   Call ClearSubData(cboRecType.name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   
   If Not mFlagProcessByUser Or Not mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearSubData("txtMakeCode")
   
   mFlagMakeCodeOK = False
   mFlagPartCodeOK = False
   
BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsMake As clsMake
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMakeCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMake(clsMake, txtMakeCode.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = clsMake.MakeCode
   txtMakeName.Text = clsMake.MakeName
   mMakeID = clsMake.MakeID
   
   mFlagMakeCodeOK = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle

   If Not mFlagProcessByUser Or Not mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearSubData("txtPartCode")
   
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsInventory As clsInventory
   Dim pPartTypeCode As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mMakeID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Len(Trim$(txtPartCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case EncodeRecType(cboRecType.listindex)
      Case CONST_REC_TYPE_D
         pPartTypeCode = "11"
      Case CONST_REC_TYPE_R
         pPartTypeCode = "12"
   End Select
   
   If Not GetInventory(clsInventory, mMakeID, txtPartCode.Text, pPartTypeCode, True, mPartID) Then
      GoTo BEFORE_EXIT
   End If
   
   txtPartCode.Text = clsInventory.PartCode
   txtPartName.Text = clsInventory.PartName
   mPartID = clsInventory.PartID
   txtPartTypeCode.Text = clsInventory.PartTypeCode
   txtPartTypeName.Text = clsInventory.PartTypeName
   txtUnitName.Text = clsInventory.UnitName
   
   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyPress")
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
   
   If mCArray(grdData.row, CONST_REC_TYPE) = CONST_REC_TYPE_D Then
      cboRecType.listindex = 0
   ElseIf mCArray(grdData.row, CONST_REC_TYPE) = CONST_REC_TYPE_R Then
      cboRecType.listindex = 1
   End If
   
   txtMakeCode.Text = mCArray(grdData.row, CONST_MAKE_CODE)
   txtMakeName.Text = mCArray(grdData.row, CONST_MAKE_NAME)
   mMakeID = mCArray(grdData.row, CONST_MAKE_ID)
   txtPartCode.Text = mCArray(grdData.row, CONST_PART_CODE)
   txtPartName.Text = mCArray(grdData.row, CONST_PART_NAME)
   mPartID = mCArray(grdData.row, CONST_PART_ID)
   txtPartTypeCode.Text = mCArray(grdData.row, CONST_PART_TYPE_CODE)
   txtPartTypeName.Text = mCArray(grdData.row, CONST_PART_TYPE_NAME)
   txtUnitName.Text = mCArray(grdData.row, CONST_UNIT_SHORT_NAME)
   txtQuantity.Text = Format_Number(mCArray(grdData.row, CONST_QUANTITY), 0, True)
   txtPartRemark.Text = mCArray(grdData.row, CONST_PART_REMARK)
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   
   If index <> CONST_D_REC_DATE Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_D_REC_DATE).Text, True, , , False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckRecType Then
      mskDate(CONST_D_PAY_DATE).Text = mskDate(CONST_D_REC_DATE).Text
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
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
      
   SmartTab.AddMenu "รายการพัสดุ"
   SmartTab.AddMenu "ข้อมูลการลงนาม"
   SmartTab.ShowMenu
   SmartTab.Selected(0) = True
   
   cboRecType.Clear
   cboRecType.AddItem CONST_REC_TYPE_DESC_D
   cboRecType.AddItem CONST_REC_TYPE_DESC_R
   cboRecType.listindex = 0
   
   cboAuditName.Clone = gCboOfficer
   cboAuditName.LockLevel = cbsOffice
   
   cboAccName.Clone = gCboOfficer
   cboAccName.LockLevel = cbsOffice
   
   cboSenderName.Clone = gCboOfficer
   cboSenderName.LockLevel = cbsOffice
   
   cboStoreName.Clone = gCboOfficer
   cboStoreName.LockLevel = cbsOffice
   
   cboHeadStoreName.Clone = gCboOfficer
   cboHeadStoreName.LockLevel = cbsOffice
   
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
   
   cboHeadOffName.Clone = gCboOfficer
   cboHeadOffName.LockLevel = cbsOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   txtDocNo.TabIndex = index
   index = index + 1
   cmdDocNo.TabIndex = index
   index = index + 1
   mskDate(CONST_D_DOC_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_DOC_DATE).TabIndex = index
   index = index + 1
   mskDate(CONST_D_REC_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_REC_DATE).TabIndex = index
   index = index + 1
   mskDate(CONST_D_PAY_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_PAY_DATE).TabIndex = index
   index = index + 1
   mskFromOrgCode.TabIndex = index
   index = index + 1
   cmdFromOrg.TabIndex = index
   index = index + 1
   cmdRepairReq.TabIndex = index
   index = index + 1
   txtRemark.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   cboRecType.TabIndex = index
   index = index + 1
   txtMakeCode.TabIndex = index
   index = index + 1
   cmdMake.TabIndex = index
   index = index + 1
   txtPartCode.TabIndex = index
   index = index + 1
   cmdPart.TabIndex = index
   index = index + 1
   txtQuantity.TabIndex = index
   index = index + 1
   cmdAddItem.TabIndex = index
   index = index + 1
   cmdEditItem.TabIndex = index
   index = index + 1
   cmdDeleteItem.TabIndex = index
   index = index + 1
   cmdSaveItem.TabIndex = index
   index = index + 1
   cmdCancelItem.TabIndex = index
   index = index + 1
   cboAuditName.TabIndex = index
   index = index + 1
   txtAuditPosition.TabIndex = index
   index = index + 1
   mskDate(CONST_D_AUDIT_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_AUDIT_DATE).TabIndex = index
   index = index + 1
   cboAccName.TabIndex = index
   index = index + 1
   txtAccPosition.TabIndex = index
   index = index + 1
   mskDate(CONST_D_ACC_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_ACC_DATE).TabIndex = index
   index = index + 1
   cboSenderName.TabIndex = index
   index = index + 1
   txtSenderPosition.TabIndex = index
   index = index + 1
   mskDate(CONST_D_SENDER_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_SENDER_DATE).TabIndex = index
   index = index + 1
   cboStoreName.TabIndex = index
   index = index + 1
   txtStorePosition.TabIndex = index
   index = index + 1
   mskDate(CONST_D_STORE_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_STORE_DATE).TabIndex = index
   index = index + 1
   cboHeadStoreName.TabIndex = index
   index = index + 1
   txtHeadStorePosition.TabIndex = index
   index = index + 1
   mskDate(CONST_D_HEAD_STORE_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_HEAD_STORE_DATE).TabIndex = index
   index = index + 1
   cboApprName.TabIndex = index
   index = index + 1
   txtApprPosition.TabIndex = index
   index = index + 1
   mskDate(CONST_D_APPR_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_APPR_DATE).TabIndex = index
   index = index + 1
   cboHeadOffName.TabIndex = index
   index = index + 1
   txtHeadOffPosition.TabIndex = index
   index = index + 1
   mskDate(CONST_D_HEAD_OFF_DATE).TabIndex = index
   index = index + 1
   cmdDate(CONST_D_HEAD_OFF_DATE).TabIndex = index
   index = index + 1
   cmdAdd.TabIndex = index
   index = index + 1
   cmdEdit.TabIndex = index
   index = index + 1
   cmdDelete.TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdUpdateStatus(0).TabIndex = index
   index = index + 1
   cmdUpdateStatus(1).TabIndex = index
   index = index + 1
   cmdSave.TabIndex = index
   index = index + 1
   cmdCancel.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignment = vbLeftJustify
         obj.InputStyle = eNormal
         obj.MaxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      End If
   Next
   
   txtDocNo.MaxLength = 20
   txtFromOrgName.MaxLength = 100
   txtToOrgName.MaxLength = 100
   txtRepairReqDocNo.MaxLength = 20
   txtRemark.MaxLength = 250
   
   txtMakeCode.MaxLength = 5
   txtPartCode.MaxLength = 20
   txtQuantity.InputStyle = eNumberHasComma
   txtQuantity.alignment = vbRightJustify
   txtQuantity.MaxValue = 999999
   
   txtAuditPosition.MaxLength = 100
   txtAccPosition.MaxLength = 100
   txtSenderPosition.MaxLength = 100
   txtStorePosition.MaxLength = 100
   txtHeadStorePosition.MaxLength = 100
   txtApprPosition.MaxLength = 100
   txtHeadOffPosition.MaxLength = 100
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle

   Dim frm As frmEMSS747
   
   Set frm = New frmEMSS747
   frm.show vbModal
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNo = frm.DocNo
   
   If Not GetTransComp Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการรับ", 5, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ORDER_N", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PRICE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REC_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_REMARK", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   Err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   'MainMode
   Select Case mMainMode
      Case Initial   'Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         lblRecDate.ForeColor = CONST_TEXT_BLACK
         lblPayDate.ForeColor = CONST_TEXT_BLACK
         lblFromOrg.ForeColor = CONST_TEXT_BLUE
         lblToOrg.ForeColor = CONST_TEXT_BLACK
         lblRepairReq.ForeColor = CONST_TEXT_BLUE
      
      Case Ready  'Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         
         mFlagEditForApprove = False
         
         Select Case mStatus
            Case CONST_TRANS_DOC_STATUS_OPEN
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               
               cmdUpdateStatus(0).Visible = True
               cmdUpdateStatus(1).Visible = False
               cmdUpdateStatus(0).Enabled = cBoolTag(cmdUpdateStatus(0).tag)
               
            Case CONST_TRANS_DOC_STATUS_YES
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = False
               
               cmdUpdateStatus(0).Visible = False
               cmdUpdateStatus(1).Visible = True
               cmdUpdateStatus(1).Enabled = cBoolTag(cmdUpdateStatus(1).tag)
               
            Case CONST_TRANS_DOC_STATUS_NO
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
               cmdUpdateStatus(0).Visible = True
               cmdUpdateStatus(1).Visible = False
               cmdUpdateStatus(0).Enabled = False
               
         End Select
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         lblRecDate.ForeColor = CONST_TEXT_BLACK
         lblPayDate.ForeColor = CONST_TEXT_BLACK
         lblFromOrg.ForeColor = CONST_TEXT_BLUE
         lblToOrg.ForeColor = CONST_TEXT_BLACK
         lblRepairReq.ForeColor = CONST_TEXT_BLUE
      
      Case Add       'Add
         'Default
         mToOrgID = gUser.Org_ID
         txtToOrgName.Text = gUser.Org_FullName
         
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
         mskDate(CONST_D_DOC_DATE).Enabled = True
         cmdDate(CONST_D_DOC_DATE).Enabled = True
         mskFromOrgCode.Enabled = True
         cmdFromOrg.Enabled = True
         cmdRepairReq.Enabled = True
         txtRemark.Enabled = True
         
         cboAuditName.Enabled = True
         txtAuditPosition.Enabled = True
         mskDate(CONST_D_AUDIT_DATE).Enabled = True
         cmdDate(CONST_D_AUDIT_DATE).Enabled = True
         cboAccName.Enabled = True
         txtAccPosition.Enabled = True
         mskDate(CONST_D_ACC_DATE).Enabled = True
         cmdDate(CONST_D_ACC_DATE).Enabled = True
         cboSenderName.Enabled = True
         txtSenderPosition.Enabled = True
         mskDate(CONST_D_SENDER_DATE).Enabled = True
         cmdDate(CONST_D_SENDER_DATE).Enabled = True
         cboStoreName.Enabled = True
         txtStorePosition.Enabled = True
         mskDate(CONST_D_STORE_DATE).Enabled = True
         cmdDate(CONST_D_STORE_DATE).Enabled = True
         cboHeadStoreName.Enabled = True
         txtHeadStorePosition.Enabled = True
         mskDate(CONST_D_HEAD_STORE_DATE).Enabled = True
         cmdDate(CONST_D_HEAD_STORE_DATE).Enabled = True
         cboApprName.Enabled = True
         txtApprPosition.Enabled = True
         mskDate(CONST_D_APPR_DATE).Enabled = True
         cmdDate(CONST_D_APPR_DATE).Enabled = True
         cboHeadOffName.Enabled = True
         txtHeadOffPosition.Enabled = True
         mskDate(CONST_D_HEAD_OFF_DATE).Enabled = True
         cmdDate(CONST_D_HEAD_OFF_DATE).Enabled = True
         
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         lblRecDate.ForeColor = CONST_TEXT_BLACK
         lblPayDate.ForeColor = CONST_TEXT_BLACK
         lblFromOrg.ForeColor = CONST_TEXT_BLUE
         lblToOrg.ForeColor = CONST_TEXT_BLACK
         lblRepairReq.ForeColor = CONST_TEXT_BLUE
         
      Case Edit         'Edit
         Dim blnEnabled As Boolean
         
         If Not mFlagEditForApprove Then
            cmdEdit.Visible = True
            
            Select Case mStatus
               Case CONST_TRANS_DOC_STATUS_OPEN
                  blnEnabled = True
               Case CONST_TRANS_DOC_STATUS_YES
                  blnEnabled = True
                  mSubMode = Ready
               Case CONST_TRANS_DOC_STATUS_NO
                  blnEnabled = False
                  mSubMode = Initial
            End Select
            
            lblDocNo.ForeColor = CONST_TEXT_RED
            lblDocDate.ForeColor = CONST_TEXT_BLUE
            lblRecDate.ForeColor = CONST_TEXT_BLACK
            lblPayDate.ForeColor = CONST_TEXT_BLACK
            lblFromOrg.ForeColor = CONST_TEXT_BLUE
            lblToOrg.ForeColor = CONST_TEXT_BLACK
            lblRepairReq.ForeColor = CONST_TEXT_BLUE
            
            cmdUpdateStatus(0).Visible = False
            cmdUpdateStatus(1).Visible = False
         Else
            cmdEdit.Visible = False
            blnEnabled = False
            mSubMode = Initial
            
            lblDocNo.ForeColor = CONST_TEXT_BLACK
            lblDocDate.ForeColor = CONST_TEXT_BLACK
            lblRecDate.ForeColor = CONST_TEXT_BLUE
            
            lblFromOrg.ForeColor = CONST_TEXT_BLACK
            lblToOrg.ForeColor = CONST_TEXT_BLACK
            lblRepairReq.ForeColor = CONST_TEXT_BLACK
            
            If Not CheckRecType Then
               lblPayDate.ForeColor = CONST_TEXT_BLUE
            Else
               lblPayDate.ForeColor = CONST_TEXT_BLACK
            End If
            
            mskDate(CONST_D_REC_DATE).Enabled = True
            cmdDate(CONST_D_REC_DATE).Enabled = True
            mskDate(CONST_D_PAY_DATE).Enabled = False
            cmdDate(CONST_D_PAY_DATE).Enabled = False
            
            cmdUpdateStatus(0).Visible = True
            cmdUpdateStatus(1).Visible = False
            cmdUpdateStatus(0).Enabled = False
         End If
         
         txtDocNo.Enabled = blnEnabled
         cmdDocNo.Enabled = False
         mskDate(CONST_D_DOC_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_DOC_DATE).Enabled = blnEnabled
         mskFromOrgCode.Enabled = IIf(mStatus = CONST_TRANS_DOC_STATUS_OPEN, blnEnabled, False)
         cmdFromOrg.Enabled = IIf(mStatus = CONST_TRANS_DOC_STATUS_OPEN, blnEnabled, False)
         cmdRepairReq.Enabled = IIf(mStatus = CONST_TRANS_DOC_STATUS_OPEN, blnEnabled, False)
         txtRemark.Enabled = blnEnabled
         
         cboAuditName.Enabled = blnEnabled
         txtAuditPosition.Enabled = blnEnabled
         mskDate(CONST_D_AUDIT_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_AUDIT_DATE).Enabled = blnEnabled
         cboAccName.Enabled = blnEnabled
         txtAccPosition.Enabled = blnEnabled
         mskDate(CONST_D_ACC_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_ACC_DATE).Enabled = blnEnabled
         cboSenderName.Enabled = blnEnabled
         txtSenderPosition.Enabled = blnEnabled
         mskDate(CONST_D_SENDER_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_SENDER_DATE).Enabled = blnEnabled
         cboStoreName.Enabled = blnEnabled
         txtStorePosition.Enabled = blnEnabled
         mskDate(CONST_D_STORE_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_STORE_DATE).Enabled = blnEnabled
         cboHeadStoreName.Enabled = blnEnabled
         txtHeadStorePosition.Enabled = blnEnabled
         mskDate(CONST_D_HEAD_STORE_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_HEAD_STORE_DATE).Enabled = blnEnabled
         cboApprName.Enabled = blnEnabled
         txtApprPosition.Enabled = blnEnabled
         mskDate(CONST_D_APPR_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_APPR_DATE).Enabled = blnEnabled
         cboHeadOffName.Enabled = blnEnabled
         txtHeadOffPosition.Enabled = blnEnabled
         mskDate(CONST_D_HEAD_OFF_DATE).Enabled = blnEnabled
         cmdDate(CONST_D_HEAD_OFF_DATE).Enabled = blnEnabled
         
         
         
   End Select
   
   'SubMode
   Select Case mSubMode
      Case Initial      'Initial
         grdData.Enabled = True
         
         cboRecType.Enabled = False
         txtMakeCode.Enabled = False
         cmdMake.Enabled = False
         txtPartCode.Enabled = False
         cmdPart.Enabled = False
         txtQuantity.Enabled = False
         txtPartRemark.Enabled = False
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
      Case Ready  'Ready
         grdData.Enabled = True
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = True
         cmdDeleteItem.Visible = True
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         If mCArray.ItemCount > 0 Then
            Select Case mStatus
               Case CONST_TRANS_DOC_STATUS_OPEN, ""
                  cboRecType.Enabled = True
                  txtMakeCode.Enabled = True
                  cmdMake.Enabled = True
                  txtPartCode.Enabled = True
                  cmdPart.Enabled = True
                  txtQuantity.Enabled = True
                  txtPartRemark.Enabled = True
                  
                  cmdAddItem.Enabled = True
                  cmdEditItem.Enabled = True
                  cmdDeleteItem.Enabled = True
                  
               Case CONST_TRANS_DOC_STATUS_YES
                  cboRecType.Enabled = False
                  txtMakeCode.Enabled = False
                  cmdMake.Enabled = False
                  txtPartCode.Enabled = False
                  cmdPart.Enabled = False
                  txtQuantity.Enabled = False
                  txtPartRemark.Enabled = True
                  
                  cmdAddItem.Enabled = False
                  cmdEditItem.Enabled = True
                  cmdDeleteItem.Enabled = False
                  
               Case CONST_TRANS_DOC_STATUS_NO
                  cboRecType.Enabled = False
                  txtMakeCode.Enabled = False
                  cmdMake.Enabled = False
                  txtPartCode.Enabled = False
                  cmdPart.Enabled = False
                  txtQuantity.Enabled = False
                  txtPartRemark.Enabled = False
                  
                  cmdAddItem.Enabled = False
                  cmdEditItem.Enabled = False
                  cmdDeleteItem.Enabled = False
                  
            End Select
         Else
            cboRecType.Enabled = False
            txtMakeCode.Enabled = False
            cmdMake.Enabled = False
            txtPartCode.Enabled = False
            cmdPart.Enabled = False
            txtQuantity.Enabled = False
            txtPartRemark.Enabled = False
            
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Enabled = False
         End If
      
      Case Add       'Add
         grdData.Enabled = False
         
         cboRecType.Enabled = True
         txtMakeCode.Enabled = True
         cmdMake.Enabled = True
         txtPartCode.Enabled = True
         cmdPart.Enabled = True
         txtQuantity.Enabled = True
         txtPartRemark.Enabled = True
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = True
         cmdCancelItem.Visible = True
         cmdAddItem.Enabled = False
         cmdSaveItem.Enabled = True
         cmdCancelItem.Enabled = True
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMainData(Optional ByVal exOption As String)
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> exOption Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = "mskFromOrgCode" Then
            obj.Text = gConstOrgFormat
         Else
            obj.Text = gConstMskDate
         End If
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
   Next
   
   lblStatus.Caption = "สถานะ -"
   mStatus = ""
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   Err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData(Optional ByVal exOption As String)
On Error GoTo ErrHandle
   
   Select Case exOption
      Case cboRecType.name
         mMakeID = ""
         txtMakeCode.Text = ""
         txtMakeName.Text = ""
         mPartID = ""
         txtPartCode.Text = ""
         txtPartName.Text = ""
      
      Case txtMakeCode.name
         mMakeID = ""
         txtMakeName.Text = ""
         mPartID = ""
         txtPartCode.Text = ""
         txtPartName.Text = ""
         
      Case txtPartCode.name
         mPartID = ""
         txtPartName.Text = ""
         
      Case Else
         cboRecType.listindex = 0
         mMakeID = ""
         txtMakeCode.Text = ""
         txtMakeName.Text = ""
         mPartID = ""
         txtPartCode.Text = ""
         txtPartName.Text = ""
         
   End Select
   
   txtPartTypeCode.Text = ""
   txtPartTypeName.Text = ""
   txtUnitName.Text = ""
   txtQuantity.Text = ""
   txtPartRemark.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   ValidateMainData = False
   
   If Not mFlagEditForApprove Then
   
      If GetLenght(txtDocNo.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, lblDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateMaskedDate(mskDate(CONST_D_DOC_DATE), lblDocDate.Caption, True) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Org(mskFromOrgCode, True, lblFromOrg.Caption) Then
         Me.Enabled = True
         If mskFromOrgCode.Enabled Then
            mskFromOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(mRepairReqID) = 0 Then
         MsgBox GetMsg(Missing_Data, lblRepairReq.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cmdRepairReq.Enabled Then
            cmdRepairReq.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mCArray.ItemCount = 0 Then
         MsgBox GetMsg(Missing_Data, "รายการพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If grdData.Enabled Then
            grdData.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      'ผู้ตรวจทาน
      If GetLenght(cboAuditName.Text) > 0 Or GetLenght(txtAuditPosition.Text) > 0 Or mskDate(CONST_D_AUDIT_DATE).Text <> gConstMskDate Then
         If GetLenght(cboAuditName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ตรวจทาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If cboAuditName.Enabled Then
               cboAuditName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If GetLenght(txtAuditPosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจทาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If txtAuditPosition.Enabled Then
               txtAuditPosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateMaskedDate(mskDate(CONST_D_AUDIT_DATE), "วันที่ลงชื่อผู้ตรวจทาน", True, 1) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      'ผู้ลงบัญชีจ่าย
      If GetLenght(cboAccName.Text) > 0 Or GetLenght(txtAccPosition.Text) > 0 Or mskDate(CONST_D_ACC_DATE).Text <> gConstMskDate Then
         If GetLenght(cboAccName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ลงบัญชีจ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If cboAccName.Enabled Then
               cboAccName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If GetLenght(txtAccPosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ลงบัญชีจ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If txtAccPosition.Enabled Then
               txtAccPosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateMaskedDate(mskDate(CONST_D_ACC_DATE), "วันที่ลงชื่อผู้ลงบัญชีจ่าย", True, 1) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      'ผู้ส่งมอบ
      If GetLenght(cboSenderName.Text) > 0 Or GetLenght(txtSenderPosition.Text) > 0 Or mskDate(CONST_D_SENDER_DATE).Text <> gConstMskDate Then
         If GetLenght(cboSenderName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ส่งมอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If cboSenderName.Enabled Then
               cboSenderName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If GetLenght(txtSenderPosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ส่งมอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If txtSenderPosition.Enabled Then
               txtSenderPosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateMaskedDate(mskDate(CONST_D_SENDER_DATE), "วันที่ลงชื่อผู้ส่งมอบ", True, 1) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      'เจ้าหน้าที่พัสดุ
      If GetLenght(cboStoreName.Text) > 0 Or GetLenght(txtStorePosition.Text) > 0 Or mskDate(CONST_D_STORE_DATE).Text <> gConstMskDate Then
         If GetLenght(cboStoreName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อเจ้าหน้าที่พัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(2) = True
            If cboStoreName.Enabled Then
               cboStoreName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If GetLenght(txtStorePosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งเจ้าหน้าที่พัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(2) = True
            If txtStorePosition.Enabled Then
               txtStorePosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateMaskedDate(mskDate(CONST_D_STORE_DATE), "วันที่ลงชื่อเจ้าหน้าที่พัสดุ", True, 2) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      'หัวหน้าพัสดุ
      If GetLenght(cboHeadStoreName.Text) > 0 Or GetLenght(txtHeadStorePosition.Text) > 0 Or mskDate(CONST_D_HEAD_STORE_DATE).Text <> gConstMskDate Then
         If GetLenght(cboHeadStoreName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อหัวหน้าพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(2) = True
            If cboHeadStoreName.Enabled Then
               cboHeadStoreName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If GetLenght(txtHeadStorePosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งหัวหน้าพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(2) = True
            If txtHeadStorePosition.Enabled Then
               txtHeadStorePosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateMaskedDate(mskDate(CONST_D_HEAD_STORE_DATE), "วันที่ลงชื่อหัวหน้าพัสดุ", True, 2) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      'ผู้อนุมัติ
      If GetLenght(cboApprName.Text) > 0 Or GetLenght(txtApprPosition.Text) > 0 Or mskDate(CONST_D_APPR_DATE).Text <> gConstMskDate Then
         If GetLenght(cboApprName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If cboApprName.Enabled Then
               cboApprName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If GetLenght(txtApprPosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If txtApprPosition.Enabled Then
               txtApprPosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateMaskedDate(mskDate(CONST_D_APPR_DATE), "วันที่ลงชื่อผู้อนุมัติ", True, 1) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      'หัวหน้าหน่วยงาน
      If GetLenght(cboHeadOffName.Text) > 0 Or GetLenght(txtHeadOffPosition.Text) > 0 Or mskDate(CONST_D_HEAD_OFF_DATE).Text <> gConstMskDate Then
         If GetLenght(cboHeadOffName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อหัวหน้าหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If cboHeadOffName.Enabled Then
               cboHeadOffName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If GetLenght(txtHeadOffPosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งหัวหน้าหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(1) = True
            If txtHeadOffPosition.Enabled Then
               txtHeadOffPosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateMaskedDate(mskDate(CONST_D_HEAD_OFF_DATE), "วันที่ลงชื่อหัวหน้าหน่วยงาน", True, 1) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      Set cls = New clsValidateCboOfficer
      Call cls.AddCombo(cboAuditName)
      Call cls.AddCombo(cboAccName)
      Call cls.AddCombo(cboSenderName)
      Call cls.AddCombo(cboApprName)
      Call cls.AddCombo(cboHeadOffName)
      Call cls.AddCombo(cboStoreName)
      Call cls.AddCombo(cboHeadStoreName)
      If Not cls.Validate Then
         GoTo BEFORE_EXIT
      End If
      
   Else
      
      If Not Validate_Date(mskDate(CONST_D_REC_DATE).Text, True, , lblRecDate.Caption) Then
         Me.Enabled = True
         If mskDate(CONST_D_REC_DATE).Enabled Then
            mskDate(CONST_D_REC_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not CheckRecType Then
         If Not Validate_Date(mskDate(CONST_D_PAY_DATE).Text, True, , lblPayDate.Caption) Then
            Me.Enabled = True
            If mskDate(CONST_D_PAY_DATE).Enabled Then
               mskDate(CONST_D_PAY_DATE).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   ValidateMainData = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   ValidateSubData = False
   
   If GetLenght(mMakeID) = 0 Then
      MsgBox GetMsg(Missing_Data, lblMake.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(mPartID) = 0 Then
      MsgBox GetMsg(Missing_Data, lblPart.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(txtQuantity.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblQuantity.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtQuantity.Enabled Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(txtQuantity.Text) <= 0 Then
      MsgBox GetMsg(Invalid_Data, lblQuantity.Caption, " จำนวนต้องมากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtQuantity.Enabled Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mPartID = mCArray(i, CONST_PART_ID) Then
         MsgBox GetMsg(Duplicate_Data, lblPart.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPartCode.Enabled Then
            txtPartCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i
   
   ValidateSubData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True, Optional ByVal smartTabIndex As Integer) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name) Then
      Me.Enabled = True
      If smartTabIndex >= 0 Then SmartTab.Selected(smartTabIndex) = True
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
   Err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function

Private Function GetTransComp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmp As String
   
   Dim pData() As String
   Dim cls As clsPipeData
   
   GetTransComp = False
   
   strServiceName = "E7_GetTransComp"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_COMPONENT) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNo = SASDGetValue(gSASc, lngSout, "DOC_NO")
   txtDocNo.Text = mDocNo
   mTransID = SASDGetValue(gSASc, lngSout, "TRANS_ID")
   mskDate(CONST_D_DOC_DATE).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   
   strTmp = SASDGetValue(gSASc, lngSout, "REC_DATE")
   mskDate(CONST_D_REC_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   strTmp = SASDGetValue(gSASc, lngSout, "PAY_DATE")
   mskDate(CONST_D_PAY_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   mskFromOrgCode.Text = Format_Org(SASDGetValue(gSASc, lngSout, "FROM_ORG_CODE") & SASDGetValue(gSASc, lngSout, "FROM_ORG_SUBCODE"))
   txtFromOrgName.Text = SASDGetValue(gSASc, lngSout, "FROM_ORG_NAME")
   mFromOrgID = SASDGetValue(gSASc, lngSout, "FROM_ORG_ID")
   txtToOrgName.Text = SASDGetValue(gSASc, lngSout, "TO_ORG_CODE") & "-" & SASDGetValue(gSASc, lngSout, "TO_ORG_SUBCODE") & " " & SASDGetValue(gSASc, lngSout, "TO_ORG_NAME")
   mToOrgID = SASDGetValue(gSASc, lngSout, "TO_ORG_ID")
   mRepairReqID = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_ID")
   txtRepairReqDocNo.Text = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_NO")
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
   
   mStatus = SASDGetValue(gSASc, lngSout, "FLAG_REC")
   lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mStatus)
   
   cboAuditName.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_NAME")
   txtAuditPosition.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_AUDIT_DATE")
   mskDate(CONST_D_AUDIT_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboAccName.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_NAME")
   txtAccPosition.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_ACC_DATE")
   mskDate(CONST_D_ACC_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboSenderName.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_NAME")
   txtSenderPosition.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_SENDER_DATE")
   mskDate(CONST_D_SENDER_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_NAME")
   txtStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_STORE_DATE")
   mskDate(CONST_D_STORE_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_NAME")
   txtHeadStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_DATE")
   mskDate(CONST_D_HEAD_STORE_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_NAME")
   txtApprPosition.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_APPR_DATE")
   mskDate(CONST_D_APPR_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadOffName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_NAME")
   txtHeadOffPosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_DATE")
   mskDate(CONST_D_HEAD_OFF_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   txtCreateUser.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   'Data Detail
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_TRANS_ID, "TRANS_ID_DETAIL")
      Call .SetValue(CONST_TRANS_ORDER_N, "TRANS_ORDER_N")
      Call .SetValue(CONST_PART_ID, "PART_ID")
      Call .SetValue(CONST_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
      Call .SetValue(CONST_PART_TYPE_NAME, "PART_TYPE_NAME")
      Call .SetValue(CONST_MAKE_ID, "MAKE_ID")
      Call .SetValue(CONST_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_QUANTITY, "QUANTITY")
      Call .SetValue(CONST_PRICE, "PRICE")
      Call .SetValue(CONST_REC_TYPE, "REC_TYPE")
      Call .SetValue(CONST_PART_REMARK, "PART_REMARK")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_SEQUENCE) = i + 1
         pData(CONST_TRANS_ORDER_N) = .GetValue(CONST_TRANS_ORDER_N)
         pData(CONST_TRANS_ID) = .GetValue(CONST_TRANS_ID)
         pData(CONST_PART_ID) = .GetValue(CONST_PART_ID)
         pData(CONST_PART_CODE) = .GetValue(CONST_PART_CODE)
         pData(CONST_PART_NAME) = .GetValue(CONST_PART_NAME)
         pData(CONST_PART_TYPE_CODE) = .GetValue(CONST_PART_TYPE_CODE)
         pData(CONST_PART_TYPE_NAME) = .GetValue(CONST_PART_TYPE_NAME)
         pData(CONST_MAKE_ID) = .GetValue(CONST_MAKE_ID)
         pData(CONST_MAKE_CODE) = .GetValue(CONST_MAKE_CODE)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_QUANTITY) = Format_Number(.GetValue(CONST_QUANTITY), 0, True)
         pData(CONST_PRICE) = Format_Number(.GetValue(CONST_PRICE), 2, True)
         pData(CONST_REC_TYPE) = .GetValue(CONST_REC_TYPE)
         pData(CONST_REC_TYPE_DESC) = DecodeRecType(pData(CONST_REC_TYPE))
         pData(CONST_PART_REMARK) = .GetValue(CONST_PART_REMARK)
         
         mCArray.Add (pData)
      Next i
      
   End With
   
   mCGridEx.Rebind
   
   GetTransComp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetTransComp")
   Err.Raise gErrhandler.LastErrNo, "GetTransComp", gErrhandler.LastErrMsg
End Function

Private Function InsertTransComp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   InsertTransComp = False
   
   strServiceName = "E7_InsTransComp"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(CONST_D_DOC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(CONST_D_DOC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_COMPONENT) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG_ID", mFromOrgID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_ORG_ID", mToOrgID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_ID", mRepairReqID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(CONST_D_AUDIT_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(CONST_D_ACC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(CONST_D_SENDER_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(CONST_D_STORE_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(CONST_D_HEAD_STORE_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(CONST_D_APPR_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(CONST_D_HEAD_OFF_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_QUANTITY), 0, False), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "REC_TYPE", mCArray(i, CONST_REC_TYPE), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_REMARK", mCArray(i, CONST_PART_REMARK), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_COUNT", Trim$(str(mCArray.ItemCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNo = Trim$(txtDocNo.Text)
   
   InsertTransComp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertTransComp")
   Err.Raise gErrhandler.LastErrNo, "InsertTransComp", gErrhandler.LastErrMsg
End Function

Private Function UpdateTransComp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   UpdateTransComp = False
   
   strServiceName = "E7_UpdTransComp"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(CONST_D_DOC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(CONST_D_DOC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG_ID", mFromOrgID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_ID", mRepairReqID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(mskDate(CONST_D_REC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_DATE", DateDMY2YMD(mskDate(CONST_D_PAY_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(CONST_D_AUDIT_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(CONST_D_ACC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(CONST_D_SENDER_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(CONST_D_STORE_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(CONST_D_HEAD_STORE_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(CONST_D_APPR_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(CONST_D_HEAD_OFF_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_QUANTITY), 0, False), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "REC_TYPE", mCArray(i, CONST_REC_TYPE), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_REMARK", mCArray(i, CONST_PART_REMARK), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "TRANS_ORDER_N", mCArray(i, CONST_TRANS_ORDER_N), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_COUNT", Trim$(str(mCArray.ItemCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNo = Trim$(txtDocNo.Text)
   
   UpdateTransComp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateTransComp")
   Err.Raise gErrhandler.LastErrNo, "UpdateTransComp", gErrhandler.LastErrMsg
End Function

Private Function DeleteTransComp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   DeleteTransComp = False
   
   strServiceName = "E7_DelTransComp"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteTransComp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteTransComp")
   Err.Raise gErrhandler.LastErrNo, "DeleteTransComp", gErrhandler.LastErrMsg
End Function

Private Function ApproveTransComp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   ApproveTransComp = False
   
   strServiceName = "E7_ApproveTransComp"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(mskDate(CONST_D_REC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_DATE", DateDMY2YMD(mskDate(CONST_D_PAY_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ApproveTransComp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveTransComp")
   Err.Raise gErrhandler.LastErrNo, "ApproveTransComp", gErrhandler.LastErrMsg
End Function

Private Function CancelTransComp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   CancelTransComp = False
   
   strServiceName = "E7_CancelTransComp"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelTransComp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelTransComp")
   Err.Raise gErrhandler.LastErrNo, "CancelTransComp", gErrhandler.LastErrMsg
End Function

Private Function EncodeRecType(index As Integer) As String
On Error GoTo ErrHandle

   Select Case index
      Case 0
         EncodeRecType = CONST_REC_TYPE_D
      Case 1
         EncodeRecType = CONST_REC_TYPE_R
      Case Else
         EncodeRecType = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeRecType")
   Err.Raise gErrhandler.LastErrNo, "EncodeRecType", gErrhandler.LastErrMsg
End Function

Private Function DecodeRecType(Status As String) As String
On Error GoTo ErrHandle
   
   Select Case Status
      Case CONST_REC_TYPE_R
         DecodeRecType = CONST_REC_TYPE_DESC_R
      Case CONST_REC_TYPE_D
         DecodeRecType = CONST_REC_TYPE_DESC_D
      Case Else
         DecodeRecType = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeRecType")
   Err.Raise gErrhandler.LastErrNo, "DecodeRecType", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle

   Select Case Status
      Case CONST_TRANS_DOC_STATUS_OPEN
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_OPEN
      Case CONST_TRANS_DOC_STATUS_YES
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_YES
      Case CONST_TRANS_DOC_STATUS_NO
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_NO
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function CheckRecType() As Boolean
On Error GoTo ErrHandle
   
   CheckRecType = False
   
   Dim i As Integer
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, CONST_REC_TYPE) = CONST_REC_TYPE_R Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   CheckRecType = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckRecType")
   Err.Raise gErrhandler.LastErrNo, "CheckRecType", gErrhandler.LastErrMsg
End Function

Private Sub cboAuditName_Click()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboAuditName_Change()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboAccName_Click()
   txtAccPosition.Text = cboAccName.Text2
End Sub

Private Sub cboAccName_Change()
   txtAccPosition.Text = cboAccName.Text2
End Sub

Private Sub cboSenderName_Click()
   txtSenderPosition.Text = cboSenderName.Text2
End Sub

Private Sub cboSenderName_Change()
   txtSenderPosition.Text = cboSenderName.Text2
End Sub

Private Sub cboApprName_Click()
   txtApprPosition.Text = cboApprName.Text2
End Sub

Private Sub cboApprName_Change()
   txtApprPosition.Text = cboApprName.Text2
End Sub

Private Sub cboHeadOffName_Click()
   txtHeadOffPosition.Text = cboHeadOffName.Text2
End Sub

Private Sub cboHeadOffName_Change()
   txtHeadOffPosition.Text = cboHeadOffName.Text2
End Sub

Private Sub cboStoreName_Click()
   txtStorePosition.Text = cboStoreName.Text2
End Sub

Private Sub cboStoreName_Change()
   txtStorePosition.Text = cboStoreName.Text2
End Sub

Private Sub cboHeadstoreName_Click()
   txtHeadStorePosition.Text = cboHeadStoreName.Text2
End Sub

Private Sub cboHeadstoreName_Change()
   txtHeadStorePosition.Text = cboHeadStoreName.Text2
End Sub
