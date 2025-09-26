VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS524 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS524.frx":0000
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
   Begin VB.CommandButton cmdDoc 
      Caption         =   "ข้อมูลการปรับปรุงสินทรัพย์"
      Height          =   300
      Left            =   7290
      TabIndex        =   26
      Top             =   6600
      Width           =   2085
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ส่งข้อมูลเพื่อยืนยัน"
      Height          =   300
      Left            =   4680
      TabIndex        =   25
      Top             =   6600
      Width           =   2505
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   30
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้อมูลเครื่องจักรกล"
         Height          =   2775
         Left            =   120
         TabIndex        =   52
         Top             =   1560
         Width           =   11445
         Begin EMS.SmartTextBox txtOrgCode 
            Height          =   315
            Index           =   0
            Left            =   2070
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   1140
            Width           =   900
            _ExtentX        =   1588
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtMachineCode 
            Height          =   315
            Left            =   2070
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   780
            Width           =   1320
            _ExtentX        =   2328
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2070
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   420
            Width           =   735
            _ExtentX        =   1296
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
         Begin EMS.SmartTextBox txtBrandRev 
            Height          =   315
            Left            =   2070
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1500
            Width           =   4380
            _ExtentX        =   7726
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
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
         Begin EMS.SmartTextBox txtOrgDesc 
            Height          =   315
            Index           =   0
            Left            =   3030
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1140
            Width           =   3420
            _ExtentX        =   6033
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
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
         Begin EMS.SmartTextBox txtMachineDesc 
            Height          =   315
            Left            =   3450
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   780
            Width           =   3000
            _ExtentX        =   5292
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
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
         Begin GridEX20.GridEX grdData 
            Height          =   2430
            Left            =   6570
            TabIndex        =   11
            Top             =   210
            Width           =   4755
            _ExtentX        =   8387
            _ExtentY        =   4286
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
            FormatStyle(1)  =   "frmEMSS524.frx":0005
            FormatStyle(2)  =   "frmEMSS524.frx":0161
            FormatStyle(3)  =   "frmEMSS524.frx":0211
            FormatStyle(4)  =   "frmEMSS524.frx":02C5
            FormatStyle(5)  =   "frmEMSS524.frx":039D
            FormatStyle(6)  =   "frmEMSS524.frx":0455
            FormatStyle(7)  =   "frmEMSS524.frx":0535
            ImageCount      =   0
            PrinterProperties=   "frmEMSS524.frx":0555
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   90
            TabIndex        =   56
            Top             =   1200
            Width           =   1860
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   390
            TabIndex        =   55
            Top             =   840
            Width           =   1560
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ/รุ่น"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   1365
            TabIndex        =   54
            Top             =   1560
            Width           =   585
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   1080
            TabIndex        =   53
            Top             =   480
            Width           =   870
         End
      End
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9210
         TabIndex        =   32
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6450
         TabIndex        =   33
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
         Left            =   3330
         TabIndex        =   34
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   720
         TabIndex        =   35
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
         Height          =   1335
         Left            =   120
         TabIndex        =   31
         Top             =   240
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6510
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3630
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   247
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1440
            TabIndex        =   0
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1440
            TabIndex        =   4
            Top             =   720
            Width           =   9255
            _ExtentX        =   16325
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
            Left            =   5340
            TabIndex        =   2
            Top             =   240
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
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7920
            TabIndex        =   51
            Top             =   270
            Width           =   45
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ - "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   6750
            TabIndex        =   46
            Top             =   270
            Width           =   1095
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4380
            TabIndex        =   42
            Top             =   270
            Width           =   855
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สาเหตุที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   41
            Top             =   750
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่จัดทำ"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   240
            TabIndex        =   40
            Top             =   270
            Width           =   1095
         End
      End
      Begin VB.Frame fra1 
         BackColor       =   &H00FFFFFF&
         Height          =   1575
         Left            =   120
         TabIndex        =   43
         Top             =   4320
         Width           =   11445
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   6330
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   300
            Index           =   1
            Left            =   4170
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin EMS.SmartTextBox txtBalance 
            Height          =   315
            Left            =   3000
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   600
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   5160
            TabIndex        =   17
            Top             =   600
            Width           =   1575
            _ExtentX        =   2778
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   3000
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   240
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtIncreaseAgeOld 
            Height          =   315
            Left            =   3000
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   960
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtIncreaseAge 
            Height          =   315
            Left            =   5160
            TabIndex        =   19
            Top             =   960
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxLength       =   2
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
            Index           =   2
            Left            =   5160
            TabIndex        =   14
            Top             =   240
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
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   4800
            TabIndex        =   50
            Top             =   240
            Width           =   195
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดอายุการใช้งานมาตรฐานใหม่ (ปี)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Left            =   180
            TabIndex        =   49
            Top             =   990
            Width           =   2715
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   4800
            TabIndex        =   48
            Top             =   990
            Width           =   195
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่พร้อมใช้งาน/พร้อมโอน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   840
            TabIndex        =   47
            Top             =   270
            Width           =   2055
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   4800
            TabIndex        =   45
            Top             =   630
            Width           =   195
         End
         Begin VB.Shape shpFra4 
            Height          =   4575
            Left            =   0
            Top             =   5000
            Width           =   11655
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "มูลค่าสินทรัพย์"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1800
            TabIndex        =   44
            Top             =   600
            Width           =   1095
         End
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   39
         Top             =   6060
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8130
         TabIndex        =   38
         Top             =   6060
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Index           =   0
         Left            =   2460
         TabIndex        =   37
         Top             =   6060
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   6060
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   21
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   22
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   24
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4680
      TabIndex        =   23
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   20
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9420
      TabIndex        =   27
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10545
      TabIndex        =   28
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10560
      TabIndex        =   29
      Top             =   6600
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS524"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS524"
Private Const FORM_TITLE = "แก้ไขการปรับปรุงสินทรัพย์จากการซ่อมปรับปรุงสภาพ"
Private Const SCREEN_ID = "EMSS524"
Private Const PROJECT_RET_DELETE_FAIL = "6"
Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mSCREEN_NO As String
Private mScreenMasterMode As TypeMode
Private mStatus As String
Private Enum COL_GRID
DOC_DATE = 0
DOC_NO
SUM_EXPENSE
REPAIR_ORG_NAME
CLOSE_DATE
REPAIR_ORG_FULLCODE
REPAIR_REQ_ID
COL_COUNT
End Enum
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private Const CONST_Y_DISPLAY = "ยังไม่ปรับปรุง"
Private Const CONST_N_DISPLAY = "ปรับปรุงแล้ว"
Private mOVERHAUL_ID As String
Private mBUDGET_YEAR As String
Private mDOH_ID As String
Private mORG_ID As String
Private mADJ_OVERHAUL_ID As String

Private mBlnFormLoad As Boolean
Private mBlnAccImplementFlag As Boolean

Private Function LoadE5_GetAdjOverhaul(ByVal sServiceOption) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   Dim blnEOF As Boolean
   
   Dim ADJ_OVERHAUL_ID As String
   Dim DOC_NO As String
   Dim DOC_DATE As String
   
   Dim OVERHAUL_ID As String
   Dim REMARK As String
   Dim USABLE_DATE_FROM As String
   Dim USABLE_DATE_TO As String
   Dim INCREASE_AGE_FROM As String
   Dim INCREASE_AGE_TO As String
   Dim COST_FROM As String
   Dim COST_TO As String
   Dim CREATE_USER As String
   Dim CREATE_DATETIME As String
   Dim UPDATE_USER As String
   Dim UPDATE_DATETIME As String
   Dim Doc_Status As String
   Dim acc_imp_flag As String

   LoadE5_GetAdjOverhaul = False
   strServiceName = "E5_GetAdjOverhaul"
   mCArray.Clear
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mADJ_OVERHAUL_ID <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "ADJ_OVERHAUL_ID", mADJ_OVERHAUL_ID) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtDocNo.Text <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO", txtDocNo.Text) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
'   If mskDate(0).Text <> gConstMskDate Then
'      If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim(mskDate(0).Text))) Then
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", sServiceOption) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ADJ_OVERHAUL_ID = SASDGetValue(gSASc, lngSout, "ADJ_OVERHAUL_ID")
   ADJ_OVERHAUL_ID = Trim$(GetParam(ADJ_OVERHAUL_ID, 1, blnEOF))
   
   DOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   DOC_NO = Trim$(GetParam(DOC_NO, 1, blnEOF))
   
   DOC_DATE = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   DOC_DATE = Trim$(GetParam(DOC_DATE, 1, blnEOF))
   
   OVERHAUL_ID = SASDGetValue(gSASc, lngSout, "OVERHAUL_ID")
   OVERHAUL_ID = Trim$(GetParam(OVERHAUL_ID, 1, blnEOF))
   
   REMARK = SASDGetValue(gSASc, lngSout, "REMARK")
   REMARK = Trim$(GetParam(REMARK, 1, blnEOF))
   
   USABLE_DATE_FROM = SASDGetValue(gSASc, lngSout, "USABLE_DATE_FROM")
   USABLE_DATE_FROM = Trim$(GetParam(USABLE_DATE_FROM, 1, blnEOF))
   
   USABLE_DATE_TO = SASDGetValue(gSASc, lngSout, "USABLE_DATE_TO")
   USABLE_DATE_TO = Trim$(GetParam(USABLE_DATE_TO, 1, blnEOF))
   If USABLE_DATE_TO = "" Then
      USABLE_DATE_TO = USABLE_DATE_FROM
   End If
   
   INCREASE_AGE_FROM = SASDGetValue(gSASc, lngSout, "INCREASE_AGE_FROM")
   INCREASE_AGE_FROM = Trim$(GetParam(INCREASE_AGE_FROM, 1, blnEOF))
   
   INCREASE_AGE_TO = SASDGetValue(gSASc, lngSout, "INCREASE_AGE_TO")
   INCREASE_AGE_TO = Trim$(GetParam(INCREASE_AGE_TO, 1, blnEOF))
   If INCREASE_AGE_TO = "" Then
      INCREASE_AGE_TO = INCREASE_AGE_FROM
   End If
   
   COST_FROM = SASDGetValue(gSASc, lngSout, "COST_FROM")
   COST_FROM = Trim$(GetParam(COST_FROM, 1, blnEOF))
   
   COST_TO = SASDGetValue(gSASc, lngSout, "COST_TO")
   COST_TO = Trim$(GetParam(COST_TO, 1, blnEOF))
   If COST_TO = "" Then
      COST_TO = COST_FROM
   End If
   
   acc_imp_flag = SASDGetValue(gSASc, lngSout, "ACC_IMPLEMENT_FLAG")
   acc_imp_flag = Trim$(GetParam(acc_imp_flag, 1, blnEOF))
   If acc_imp_flag = "Y" Then
      mBlnAccImplementFlag = True
   Else
      mBlnAccImplementFlag = False
   End If
   
   CREATE_USER = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   CREATE_USER = Trim$(GetParam(CREATE_USER, 1, blnEOF))
   
   CREATE_DATETIME = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   CREATE_DATETIME = Trim$(GetParam(CREATE_DATETIME, 1, blnEOF))
   
   UPDATE_USER = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   UPDATE_USER = Trim$(GetParam(UPDATE_USER, 1, blnEOF))
   
   UPDATE_DATETIME = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   UPDATE_DATETIME = Trim$(GetParam(UPDATE_DATETIME, 1, blnEOF))
   
   Doc_Status = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   Doc_Status = Trim$(GetParam(Doc_Status, 1, blnEOF))
   mADJ_OVERHAUL_ID = ADJ_OVERHAUL_ID
   txtDocNo.Text = DOC_NO
   If DOC_DATE <> "" Then
      mskDate(0).Text = ThaiDate(DOC_DATE)
   End If
   mOVERHAUL_ID = OVERHAUL_ID
   txtRemark.Text = REMARK
   If USABLE_DATE_FROM <> "" Then
      mskDate(1).Text = ThaiDate(USABLE_DATE_FROM)
   End If
   If USABLE_DATE_TO <> "" Then
      mskDate(2).Text = ThaiDate(USABLE_DATE_TO)
   End If
   txtIncreaseAgeOld.Text = Format_Number(INCREASE_AGE_FROM, "0", False)
   If INCREASE_AGE_TO <> "" Then
      txtIncreaseAge.Text = Format_Number(INCREASE_AGE_TO, "0", False)
   End If
   txtBalance.Text = Format_Number(COST_FROM, "2", False)
   If COST_TO <> "" Then
      txtAmount.Text = Format_Number(COST_TO, "2", False)
   End If
   txtCreater.Text = CREATE_USER
   txtUpdater.Text = UPDATE_USER
   If CREATE_DATETIME <> "" Then
      txtCreateDate.Text = ThaiDate(CREATE_DATETIME)
   End If
   If UPDATE_DATETIME <> "" Then
      txtUpdateDate.Text = ThaiDate(UPDATE_DATETIME)
   End If
   
   mStatus = Trim(Doc_Status)
   
   If mStatus = ADJ_DOC_STATUS_O Then
      lblStatus.Caption = ADJ_STATUS_O
   ElseIf mStatus = ADJ_DOC_STATUS_S Then
      lblStatus.Caption = ADJ_STATUS_S
   ElseIf mStatus = ADJ_DOC_STATUS_C Then
      lblStatus.Caption = ADJ_STATUS_C
   Else
      lblStatus.Caption = "ไม่ยืนยันปรับปรุงสินทรัพย์"
   End If

   LoadE5_GetAdjOverhaul = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadE5_GetAdjOverhaul")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataGetOverHaul() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   Dim blnEOF As Boolean
   
   Dim out_BUDGET_YEAR As String
   Dim out_DOH_ID As String
   Dim out_doh_no As String
   Dim out_DOH_NAME As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_MAKE_MODEL_NAME As String
   Dim out_USABLE_DATE As String
   Dim out_COST As String
   Dim out_INCREASE_AGE As String
   Dim out_remark As String
   Dim out_status As String
   Dim out_CREATE_USER As String
   Dim out_CREATE_DATETIME As String
   Dim out_UPDATE_USER As String
   Dim out_UPDATE_DATETIME As String
   Dim out_doc_date As String
   Dim out_DOC_NO As String
   Dim out_REPAIR_ORG_FULLCODE As String
   Dim out_REPAIR_ORG_NAME As String
   Dim out_CLOSE_DATE As String
   Dim out_SUM_EXPENSE  As String

   Dim lng_doc_date As Long
   Dim lng_DOC_NO As Long
   Dim lng_REPAIR_ORG_FULLCODE As Long
   Dim lng_REPAIR_ORG_NAME As Long
   Dim lng_CLOSE_DATE As Long
   Dim lng_SUM_EXPENSE As Long

   LoadDataGetOverHaul = False
   strServiceName = "E5_GetOverhaul"
   mCArray.Clear
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mOVERHAUL_ID <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "OVERHAUL_ID", mOVERHAUL_ID) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   lng_doc_date = 1
   lng_DOC_NO = 1
   lng_REPAIR_ORG_FULLCODE = 1
   lng_REPAIR_ORG_NAME = 1
   lng_CLOSE_DATE = 1
   lng_SUM_EXPENSE = 1
   
   out_BUDGET_YEAR = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   out_DOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   out_doh_no = SASDGetValue(gSASc, lngSout, "DOH_NO")
   out_DOH_NAME = SASDGetValue(gSASc, lngSout, "DOH_NAME")
   out_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   out_MAKE_MODEL_NAME = SASDGetValue(gSASc, lngSout, "MAKE_MODEL_NAME")
   out_USABLE_DATE = SASDGetValue(gSASc, lngSout, "USABLE_DATE")
   out_COST = SASDGetValue(gSASc, lngSout, "COST")
   out_INCREASE_AGE = SASDGetValue(gSASc, lngSout, "INCREASE_AGE")
   out_remark = SASDGetValue(gSASc, lngSout, "REMARK")
   out_status = SASDGetValue(gSASc, lngSout, "STATUS")
   out_CREATE_USER = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   out_UPDATE_DATETIME = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   
   out_doc_date = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   out_DOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   out_REPAIR_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_FULLCODE")
   out_REPAIR_ORG_NAME = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_NAME")
   out_CLOSE_DATE = SASDGetValue(gSASc, lngSout, "CLOSE_DATE")
   out_SUM_EXPENSE = SASDGetValue(gSASc, lngSout, "SUM_EXPENSE")
   
   txtYear.Text = out_BUDGET_YEAR
   txtMachineCode.Text = Format_Machine(out_doh_no)
   txtMachineDesc.Text = out_DOH_NAME
   txtOrgDesc(0).Text = out_ORG_NAME
   txtOrgCode(0).Text = Format_OrgAddress(out_ORG_FULLCODE)
   txtBrandRev.Text = out_MAKE_MODEL_NAME

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(COL_GRID.COL_COUNT - 1) As String
   For i = 1 To lngRecordCount
      lngRow = i - 1
      pData(COL_GRID.DOC_DATE) = Trim$(GetParam(out_doc_date, lng_doc_date, blnEOF))
      pData(COL_GRID.DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(COL_GRID.REPAIR_ORG_FULLCODE) = Trim$(GetParam(out_REPAIR_ORG_FULLCODE, lng_REPAIR_ORG_FULLCODE, blnEOF))
      pData(COL_GRID.REPAIR_ORG_NAME) = Trim$(GetParam(out_REPAIR_ORG_NAME, lng_REPAIR_ORG_NAME, blnEOF))
      pData(COL_GRID.CLOSE_DATE) = Trim$(GetParam(out_CLOSE_DATE, lng_CLOSE_DATE, blnEOF))
      pData(COL_GRID.SUM_EXPENSE) = Trim$(GetParam(out_SUM_EXPENSE, lng_SUM_EXPENSE, blnEOF))
      If pData(COL_GRID.DOC_DATE) <> "" Then
         pData(COL_GRID.DOC_DATE) = ThaiDate(pData(COL_GRID.DOC_DATE))
      End If
      
      If pData(COL_GRID.CLOSE_DATE) <> "" Then
         pData(COL_GRID.CLOSE_DATE) = ThaiDate(pData(COL_GRID.CLOSE_DATE))
      End If
      
      If pData(COL_GRID.SUM_EXPENSE) <> "" Then
         pData(COL_GRID.SUM_EXPENSE) = Format_Number(pData(COL_GRID.SUM_EXPENSE), 2, True)
      End If
      
      If pData(COL_GRID.REPAIR_ORG_NAME) <> "" Then
         pData(COL_GRID.REPAIR_ORG_NAME) = Format_OrgAddress(pData(COL_GRID.REPAIR_ORG_FULLCODE)) & ":" & pData(COL_GRID.REPAIR_ORG_NAME)
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   mCGridEx.Rebind
   
   LoadDataGetOverHaul = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataGetOverHaul")
   err.Raise gErrhandler.LastErrNo, "LoadDataGetOverHaul", gErrhandler.LastErrMsg
End Function
'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Function LoadE5_GetOverhaul() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   Dim blnEOF As Boolean
   
   Dim out_BUDGET_YEAR As String
   Dim out_DOH_ID As String
   Dim out_doh_no As String
   Dim out_DOH_NAME As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_MAKE_MODEL_NAME As String
   Dim out_USABLE_DATE As String
   Dim out_COST As String
   Dim out_INCREASE_AGE As String
   Dim out_remark As String
   Dim out_status As String
   Dim out_CREATE_USER As String
   Dim out_CREATE_DATETIME As String
   Dim out_UPDATE_USER As String
   Dim out_UPDATE_DATETIME As String
   Dim out_doc_date As String
   Dim out_DOC_NO As String
   Dim out_REPAIR_ORG_FULLCODE As String
   Dim out_REPAIR_ORG_NAME As String
   Dim out_CLOSE_DATE As String
   Dim out_SUM_EXPENSE  As String

   Dim lng_doc_date As Long
   Dim lng_DOC_NO As Long
   Dim lng_REPAIR_ORG_FULLCODE As Long
   Dim lng_REPAIR_ORG_NAME As Long
   Dim lng_CLOSE_DATE As Long
   Dim lng_SUM_EXPENSE As Long

   LoadE5_GetOverhaul = False
   strServiceName = "E5_GetOverhaul"
   mCArray.Clear
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mOVERHAUL_ID <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "OVERHAUL_ID", mOVERHAUL_ID) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lng_doc_date = 1
   lng_DOC_NO = 1
   lng_REPAIR_ORG_FULLCODE = 1
   lng_REPAIR_ORG_NAME = 1
   lng_CLOSE_DATE = 1
   lng_SUM_EXPENSE = 1
   
   out_BUDGET_YEAR = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   out_DOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   out_doh_no = SASDGetValue(gSASc, lngSout, "DOH_NO")
   out_DOH_NAME = SASDGetValue(gSASc, lngSout, "DOH_NAME")
   out_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   out_MAKE_MODEL_NAME = SASDGetValue(gSASc, lngSout, "MAKE_MODEL_NAME")
   out_USABLE_DATE = SASDGetValue(gSASc, lngSout, "USABLE_DATE")
   out_COST = SASDGetValue(gSASc, lngSout, "COST")
   out_INCREASE_AGE = SASDGetValue(gSASc, lngSout, "INCREASE_AGE")
   out_remark = SASDGetValue(gSASc, lngSout, "REMARK")
   out_status = SASDGetValue(gSASc, lngSout, "STATUS")
   out_CREATE_USER = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   out_UPDATE_DATETIME = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   
   out_doc_date = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   out_DOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   out_REPAIR_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_FULLCODE")
   out_REPAIR_ORG_NAME = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_NAME")
   out_CLOSE_DATE = SASDGetValue(gSASc, lngSout, "CLOSE_DATE")
   out_SUM_EXPENSE = SASDGetValue(gSASc, lngSout, "SUM_EXPENSE")

   txtYear.Text = out_BUDGET_YEAR
   mBUDGET_YEAR = out_BUDGET_YEAR
   mDOH_ID = out_DOH_ID
   txtMachineCode.Text = Format_Machine(out_doh_no)
   txtMachineDesc.Text = out_DOH_NAME
   txtOrgDesc(0).Text = out_ORG_NAME
   txtOrgCode(0).Text = Format_OrgAddress(out_ORG_FULLCODE)
   txtBrandRev.Text = out_MAKE_MODEL_NAME
   If out_USABLE_DATE <> "" Then
      mskDate(1).Text = ThaiDate(out_USABLE_DATE)
      mskDate(2).Text = ThaiDate(out_USABLE_DATE)
   End If
   If out_COST <> "" Then
      txtBalance.Text = Format_Number(out_COST, 2, True)
      txtAmount.Text = Format_Number(out_COST, 2, True)
   End If
   
   txtIncreaseAgeOld.Text = out_INCREASE_AGE
   txtIncreaseAge.Text = out_INCREASE_AGE
   
   txtCreater.Text = out_CREATE_USER
   If out_CREATE_DATETIME <> "" Then
      txtCreateDate.Text = ThaiDate(out_CREATE_DATETIME)
   End If
   txtUpdater.Text = out_UPDATE_USER
   If out_UPDATE_DATETIME <> "" Then
      txtUpdateDate.Text = ThaiDate(out_UPDATE_DATETIME)
   End If
'   mStatus = out_status
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(COL_GRID.COL_COUNT - 1) As String
   For i = 1 To lngRecordCount
      lngRow = i - 1
      pData(COL_GRID.DOC_DATE) = Trim$(GetParam(out_doc_date, lng_doc_date, blnEOF))
      pData(COL_GRID.DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(COL_GRID.REPAIR_ORG_FULLCODE) = Trim$(GetParam(out_REPAIR_ORG_FULLCODE, lng_REPAIR_ORG_FULLCODE, blnEOF))
      pData(COL_GRID.REPAIR_ORG_NAME) = Trim$(GetParam(out_REPAIR_ORG_NAME, lng_REPAIR_ORG_NAME, blnEOF))
      pData(COL_GRID.CLOSE_DATE) = Trim$(GetParam(out_CLOSE_DATE, lng_CLOSE_DATE, blnEOF))
      pData(COL_GRID.SUM_EXPENSE) = Trim$(GetParam(out_SUM_EXPENSE, lng_SUM_EXPENSE, blnEOF))
      If pData(COL_GRID.DOC_DATE) <> "" Then
         pData(COL_GRID.DOC_DATE) = ThaiDate(pData(COL_GRID.DOC_DATE))
      End If
      
      If pData(COL_GRID.CLOSE_DATE) <> "" Then
         pData(COL_GRID.CLOSE_DATE) = ThaiDate(pData(COL_GRID.CLOSE_DATE))
      End If
      
      If pData(COL_GRID.SUM_EXPENSE) <> "" Then
         pData(COL_GRID.SUM_EXPENSE) = Format_Number(pData(COL_GRID.SUM_EXPENSE), 2, True)
      End If
      
      If pData(COL_GRID.REPAIR_ORG_NAME) <> "" Then
         pData(COL_GRID.REPAIR_ORG_NAME) = Format_OrgAddress(pData(COL_GRID.REPAIR_ORG_FULLCODE)) & ":" & pData(COL_GRID.REPAIR_ORG_NAME)
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   mCGridEx.Rebind
   
'   If Trim(mStatus) = "O" Then
'      lblStatus.Caption = "จัดทำข้อมูล"
'   ElseIf Trim(mStatus) = "S" Then
'      lblStatus.Caption = "ส่งฝ่ายบัญชี"
'   ElseIf Trim(mStatus) = "C" Then
'      lblStatus.Caption = "คำนวณค่าเสื่อมแล้ว"
'   Else
'      lblStatus.Caption = ""
'   End If
   lblStatus.Caption = ""
   
   LoadE5_GetOverhaul = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function initGrid() As Boolean
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-01", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าซ่อม", 4, jgexAlignRight)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าของใช้ในโรงงาน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่ซ่อม", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดงานซ่อม", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPAIR_ORG_FULLCODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPAIR_REQ_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   m_TotalWidth = 10
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 200)
   Call mCArray.init(COL_GRID.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   mScreenMasterMode.Mode = Add
   Call bSetUI(mScreenMasterMode.Mode)
   mCArray.Clear
   mCGridEx.Rebind
'   cmdExit.Visible = False
'   cmdConfirm.Visible = True
'   cmdDoc.Visible = True
'   cmdSave.Visible = True
'   cmdCancel.Visible = True
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sBefChange As String
   If mScreenMasterMode.Mode = Edit Then
      sBefChange = "EDIT"
   Else
      sBefChange = ""
   End If
   mCArray.Clear
   mCGridEx.Rebind
   mScreenMasterMode.Mode = Initial
   
   Call bSetUI(Initial)
   If sBefChange = "EDIT" Then
      If Not LoadE5_GetAdjOverhaul("S") Then
         GoTo BEFORE_EXIT
      End If
      If Not LoadDataGetOverHaul Then
         GoTo BEFORE_EXIT
      End If
      Call Chk_Enable_Master
   End If
   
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

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS526
   
   If mBlnAccImplementFlag Then
      If Not SendAdjOverhaulToAcc(mStatus) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If mStatus = ADJ_DOC_STATUS_O Or mStatus = ADJ_DOC_STATUS_C Then
         Set frm = New frmEMSS526
         frm.ADJ_ID = mADJ_OVERHAUL_ID
         frm.PermConfirm = cBoolTag(cmdConfirm.tag)
         Load frm
         frm.show vbModal
         If frm.Cancel Then
            Unload frm
            GoTo BEFORE_EXIT
         End If
         
         Unload frm

         Set frm = Nothing
'''      ElseIf mStatus = ADJ_DOC_STATUS_C Then
'''         If Not CancelAdjOverhaulToAcc Then
'''            GoTo BEFORE_EXIT
'''         End If
      End If
   End If
   
   If Not LoadE5_GetAdjOverhaul("S") Then GoTo BEFORE_EXIT
   If Not LoadDataGetOverHaul Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master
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

Private Function SendAdjOverhaulToAcc(pStatus As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pMsg As String
   Dim sServiceOption As String
   
   sServiceOption = ""
   If pStatus = ADJ_DOC_STATUS_O Then
      sServiceOption = "A"
   ElseIf pStatus = ADJ_DOC_STATUS_S Then
      sServiceOption = "C"
   End If
   
   SendAdjOverhaulToAcc = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ADJ_OVERHAUL_ID", mADJ_OVERHAUL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E5_SendAdjOverhaulToAcc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode, , pMsg) Then GoTo BEFORE_EXIT
   SendAdjOverhaulToAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SendAdjOverhaulToAcc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function CancelAdjOverhaulToAcc() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pMsg As String
   CancelAdjOverhaulToAcc = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ADJ_OVERHAUL_ID", mADJ_OVERHAUL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E5_CancelAdjOverhaul", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode, , pMsg) Then GoTo BEFORE_EXIT
   CancelAdjOverhaulToAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CancelAdjOverhaulToAcc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalendar_Click")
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
   If MsgBox(GetMsg(Delete_Data_Confirm, FORM_TITLE), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   mOVERHAUL_ID = ""
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   lblStatus.Caption = ""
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
Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim mServiceName As String
Dim lngRetCode As Long
Dim strRetMsg As String
Delete_ToDB = False
pSASD = gSASc.SASDAlloc
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ADJ_OVERHAUL_ID", mADJ_OVERHAUL_ID) Then GoTo BEFORE_EXIT
mServiceName = "E5_DelAdjOverhaul"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, ""), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_DATABASE Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, ""), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf Trim(sData) = PROJECT_RET_DELETE_FAIL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, sData), "", vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If
Delete_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub Chk_Enable_Master()
On Error GoTo ErrHandle
If mADJ_OVERHAUL_ID = "" Then
   cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdNo.Enabled = cBoolTag(cmdNo.tag)
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = True
   cmdNo.Visible = True
   cmdAdd.Visible = True
   cmdConfirm.Visible = False
Else
'   cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
'   cmdEdit.enabled = cBoolTag(cmdEdit.tag)     'True
'   cmdDelete.enabled = cBoolTag(cmdDelete.tag)     ' True
'   cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And (mStatus = ADJ_DOC_STATUS_O)
   cmdDelete.Enabled = cBoolTag(cmdDelete.tag) And (mStatus = ADJ_DOC_STATUS_O)
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdNo.Enabled = cBoolTag(cmdNo.tag)
   cmdEdit.Visible = True
   cmdDelete.Visible = True
   cmdSearch.Visible = True
   cmdNo.Visible = True
   cmdAdd.Visible = True
   cmdConfirm.Visible = True
   
   If mBlnAccImplementFlag Then
      If mStatus = ADJ_DOC_STATUS_O Then
         cmdConfirm.Caption = "ส่งข้อมูลเพื่อยืนยัน"
         cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
      ElseIf mStatus = ADJ_DOC_STATUS_S Then
         cmdConfirm.Caption = "ยกเลิกส่งข้อมูล"
         cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
      Else
         cmdConfirm.Caption = "ยกเลิกส่งข้อมูล"
         cmdConfirm.Enabled = False
      End If
   Else
      If mStatus = ADJ_DOC_STATUS_O Then
         cmdConfirm.Caption = "ยืนยันปรับปรุงสินทรัพย์"
         cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
      ElseIf mStatus = ADJ_DOC_STATUS_C Then
'''         cmdConfirm.Caption = "รายละเอียดการปรับปรุงสินทรัพย์" 'ปิดไว้ เพราะถ้ามี adjust หลายครั้ง ก็แสดงเหมือนกัน เพราะดึงข้อมูลมาจาก a4_overhaul_deprec
'''         cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
         cmdConfirm.Caption = "ยืนยันปรับปรุงสินทรัพย์"
         cmdConfirm.Enabled = False
      Else
'''         cmdConfirm.Caption = "รายละเอียดการปรับปรุงสินทรัพย์"
'''         cmdConfirm.Enabled = False
         cmdConfirm.Caption = "ยืนยันปรับปรุงสินทรัพย์"
         cmdConfirm.Enabled = False
      End If
   End If
   
End If

If gUser.Org_Center <> "Y" Then
   cmdAdd.Enabled = False
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
   cmdConfirm.Enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Function ConfirmToDB(ByVal sServiceOpt As String, ByVal sMsg As String) As Boolean
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim s As String
   Dim z As String
   Dim r As Long
   pInSASD = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pInSASD, "OVERHAUL_ID", mOVERHAUL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pInSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   mServiceName = "E5_ConfOverhaul"
   If Not modUtil.CallService(gSASc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   
   s = gSASc.SASDGetValue(pOutSASD, RET_CODE)
   r = val(s)
   If r >= RET_INVALID_NOT_NULL Then
      s = gSASc.SASDGetValue(pOutSASD, "RET_MSG")
      z = gSASc.SASDGetValue(pOutSASD, "RET_MSG_TH")
      If Len(z) > 0 Then
         gDetail = s
         MsgBox z, vbExclamation
         GoTo BEFORE_EXIT
      End If
      Call GetResMsg(0, sMsg, s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   ConfirmToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub cmdDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS523
   Set frm = New frmEMSS523
   
   frm.OverhaulStatus = "Y"
   Load frm
   frm.show vbModal
   If Not frm.gCancel Then
      mOVERHAUL_ID = Trim(frm.gOVERHAUL_ID)
      If Not LoadE5_GetOverhaul Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
   Else

   End If
   Unload frm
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

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Edit
   Call bSetUI(mScreenMasterMode.Mode)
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

Private Sub cmdNO_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS525
   Set frm = New frmEMSS525
   Load frm
   frm.show vbModal
   If Not frm.gCancel Then
      mADJ_OVERHAUL_ID = Trim(frm.gOVERHAUL_ID)
      If Not LoadE5_GetAdjOverhaul("S") Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      If Not LoadDataGetOverHaul Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      Call Chk_Enable_Master
   Else

   End If
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrol_Click()
    On Error GoTo ErrHandle
    
    frmEMSS_307.show vbModal, Me
    
BEFORE_EXIT:
    Unload frmEMSS_307
    Set frmEMSS_307 = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrol_Click")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not Validate_Master Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   If Not LoadE5_GetAdjOverhaul("S") Then
      GoTo BEFORE_EXIT
   End If
   If Not LoadDataGetOverHaul Then
      GoTo BEFORE_EXIT
   End If
   Call Chk_Enable_Master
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS525
   Set frm = New frmEMSS525
   Load frm
   frm.show vbModal
   If Not frm.gCancel Then
      mADJ_OVERHAUL_ID = Trim(frm.gOVERHAUL_ID)
      If Not LoadE5_GetAdjOverhaul("S") Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      If Not LoadDataGetOverHaul Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      Call Chk_Enable_Master
   Else

   End If
   Unload frm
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
   If mBlnFormLoad Then
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
   End If
BEFORE_EXIT:
   mBlnFormLoad = False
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
    
   Dim i As Integer
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   
   mBlnFormLoad = True
   
   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdConfirm.tag = "CONFIRM"
   cmdDoc.tag = "FINDDOC"
   cmdNo.tag = "SEARCH"
   Call initGrid
   mScreenMasterMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
'   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   Call bSetUI(mScreenMasterMode.Mode)
   
   For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cmdDate(1).Enabled = False
   Set mLock = New clsLockUI
   Call mLock.init(Me)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub
Private Function bSetUI(ByVal enScrMode As Enum_ScrMode, Optional ByVal pBlnClearDocNo As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim sBlank As String
Dim UI As control
sBlank = ""
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)        'True
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdNo.Enabled = cBoolTag(cmdNo.tag)
         cmdConfirm.Enabled = False
         cmdPrint.Enabled = False
         cmdAdd.Visible = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = True
         cmdNo.Visible = True
         cmdSave.Visible = False
         cmdConfirm.Visible = False
         cmdPrint.Visible = False
         cmdDoc.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         lblStatus.Caption = ""
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = True
                  UI.Enabled = False
                  UI.TabStop = False
                  If UI.name = txtDocNo.name Or UI.name = txtAmount.name Or UI.name = txtIncreaseAge.name Or UI.name = txtRemark.name Then
                     UI.Enabled = True
                  End If
                  
                  If UI.name = txtDocNo.name Then
                     UI.Locked = False
                     If pBlnClearDocNo Then
                        UI.Text = ""
                        UI.tag = ""
                     End If
                  Else
                     UI.Text = ""
                     UI.tag = ""
                  End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = False
               If UI.name = mskDate(0).name Or UI.name = mskDate(1).name Or UI.name = mskDate(2).name Then
                  UI.Text = "__/__/____"
               End If
               If UI.name = mskDate(0).name Then
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdExit.name Then
                  UI.Enabled = True
               ElseIf UI.name = cmdAdd.name Or UI.name = cmdSearch.name Or UI.name = cmdNo.name Then
                  UI.Enabled = cBoolTag(UI.tag)  'True
               Else
                  UI.Enabled = False
               End If
            End If
         Next
         
      Case Enum_ScrMode.Add
         cmdAdd.Enabled = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         
         cmdConfirm.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdDoc.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         mOVERHAUL_ID = ""
         lblStatus.Caption = ""
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = True
                  UI.Enabled = False
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
                  If UI.name = txtDocNo.name Or UI.name = txtAmount.name Or UI.name = txtIncreaseAge.name Or UI.name = txtRemark.name Then
                     UI.Enabled = True
                     UI.Locked = False
                  End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = True
               If UI.name = mskDate(0).name Then
                  UI.Text = "__/__/____"
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdDate(0).name Or UI.name = cmdDate(2).name Then
                  UI.Enabled = True
               ElseIf UI.name = cmdDoc.name Then
                  UI.Enabled = cBoolTag(cmdDoc.tag)
               Else
                  UI.Enabled = False
               End If
            End If
         Next
      Case Enum_ScrMode.Edit
         cmdEdit.Enabled = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         cmdAdd.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdConfirm.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         cmdDoc.Visible = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = True
                  UI.Enabled = False
                  UI.TabStop = False
                  If UI.name = txtDocNo.name Or UI.name = txtAmount.name Or UI.name = txtIncreaseAge.name Or UI.name = txtRemark.name Then
                     UI.Enabled = True
                     UI.Locked = False
                  End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = True
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdDate(0).name Or UI.name = cmdDate(2).name Then
                  UI.Enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.Enabled = True
                  Else
                     UI.Enabled = False
                  End If
               ElseIf UI.name = cmdDoc.name Then
                  UI.Enabled = cBoolTag(cmdDoc.tag)
               Else
                  UI.Enabled = False
               End If
            End If
         Next
   End Select
   cmdDate(1).Enabled = False
   
   If gUser.Org_Center <> "Y" Then
      cmdAdd.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdConfirm.Enabled = False
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Validate_Master = False
   
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่จัดทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่จัดทำ", , True) Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(2).Text, True, , "วันที่พร้อมใช้งาน/พร้อมโอน", , False) Then
      mLock.UnlockUI
      If mskDate(2).Enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If txtAmount.Text <> "" Then
      If val(txtAmount.Text) <= 0 Then
         Call GetResMsg(0, "มูลค่าสินทรัพย์ ต้องมากกว่า 0 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAmount.Enabled Then txtAmount.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If


   If txtIncreaseAge.Text <> "" Then
      If val(txtIncreaseAge.Text) <= 0 Then
         Call GetResMsg(0, "กรุณากำหนดอายุการใช้งานมาตรฐานใหม่ (ปี) ต้องมากกว่า 0 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtIncreaseAge.Enabled Then txtIncreaseAge.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If txtIncreaseAge.Text = "" Or txtAmount.Text = "" Or mskDate(2).Text = gConstMskDate Then
      Call GetResMsg(0, "กรุณาระบุบทุกรายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(2).Enabled And mskDate(2).Text = gConstMskDate Then
         mskDate(2).SetFocus
      ElseIf txtAmount.Enabled And txtAmount.Text = "" Then
         txtAmount.SetFocus
      ElseIf txtIncreaseAge.Enabled And txtIncreaseAge.Text = "" Then
         txtIncreaseAge.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function
Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDataThai As String

Dim OVERHAUL_ID As String
Dim ORG_ID As String
Dim DOC_NO As String
Dim DOC_DATE As String
Dim USABLE_DATE_FROM  As String
Dim USABLE_DATE_TO  As String
Dim INCREASE_AGE_FROM As String
Dim INCREASE_AGE_TO As String
Dim COST_FROM As String
Dim COST_TO As String
Dim REMARK As String
Dim Doc_Status As String
Dim USER_NAME As String

Dim mServiceName As String
Dim sMsgThai As String
Insert_ToDB = False

OVERHAUL_ID = mOVERHAUL_ID
ORG_ID = gUser.ORG_ID
DOC_NO = txtDocNo.Text
DOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
USABLE_DATE_FROM = DateDMY2YMD(Trim$(mskDate(1).Text))

If Not Validate_Date(mskDate(2).Text, False, , "วันที่พร้อมใช้งาน/พร้อมโอน", , False) Then
   mLock.UnlockUI
   If mskDate(2).Enabled Then mskDate(2).SetFocus
   GoTo BEFORE_EXIT
End If

USABLE_DATE_TO = DateDMY2YMD(Trim$(mskDate(2).Text))
INCREASE_AGE_FROM = Format_Number(txtIncreaseAgeOld.Text, 0, False)
INCREASE_AGE_TO = Format_Number(txtIncreaseAge.Text, 0, False)
COST_FROM = Format_Number(txtBalance.Text, 2, False)
COST_TO = Format_Number(txtAmount.Text, 2, False)
REMARK = txtRemark.Text
Doc_Status = "O"
USER_NAME = gUser.UserName

pSASD = gSASc.SASDAlloc
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "OVERHAUL_ID", OVERHAUL_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "DOC_NO", DOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "DOC_DATE", DOC_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USABLE_DATE_FROM", USABLE_DATE_FROM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USABLE_DATE_TO", USABLE_DATE_TO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "INCREASE_AGE_FROM", INCREASE_AGE_FROM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "INCREASE_AGE_TO", INCREASE_AGE_TO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "COST_FROM", COST_FROM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "COST_TO", COST_TO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "REMARK", REMARK) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "DOC_STATUS", Doc_Status) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USER_NAME", USER_NAME) Then GoTo BEFORE_EXIT

mServiceName = "E5_InsAdjOverhaul"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   If Trim$(sDataThai) <> "" Then
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   Else
     Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & "เลขที่บันทึกข้อความ จน.1 ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sMsgThai) > 0 Then
      gDetail = sData
      MsgBox sMsgThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If
mADJ_OVERHAUL_ID = SASDGetValue(gSASc, rcode, "CUR_ADJ_OVERHUAL_ID")
Insert_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDataThai As String

Dim ADJ_OVERHAUL_ID As String
Dim OVERHAUL_ID As String
Dim ORG_ID As String
Dim DOC_NO As String
Dim DOC_DATE As String
Dim USABLE_DATE_FROM As String
Dim USABLE_DATE_TO As String
Dim INCREASE_AGE_FROM As String
Dim INCREASE_AGE_TO As String
Dim COST_FROM As String
Dim COST_TO As String
Dim REMARK As String
Dim USER_NAME As String

Dim mServiceName As String
Dim sMsgThai As String
Update_ToDB = False

ADJ_OVERHAUL_ID = mADJ_OVERHAUL_ID
OVERHAUL_ID = mOVERHAUL_ID
ORG_ID = gUser.ORG_ID
DOC_NO = txtDocNo.Text
DOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
USABLE_DATE_FROM = DateDMY2YMD(Trim$(mskDate(1).Text))

If Not Validate_Date(mskDate(2).Text, False, , "วันที่พร้อมใช้งาน/พร้อมโอน", , False) Then
   mLock.UnlockUI
   If mskDate(2).Enabled Then mskDate(2).SetFocus
   GoTo BEFORE_EXIT
End If

USABLE_DATE_TO = DateDMY2YMD(Trim$(mskDate(2).Text))
INCREASE_AGE_FROM = Replace(txtIncreaseAgeOld.Text, ",", "")
INCREASE_AGE_TO = Replace(txtIncreaseAge.Text, ",", "")
COST_FROM = Replace(txtBalance.Text, ",", "")
COST_TO = Replace(txtAmount.Text, ",", "")
REMARK = txtRemark.Text
USER_NAME = gUser.UserName

pSASD = gSASc.SASDAlloc
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ADJ_OVERHAUL_ID", ADJ_OVERHAUL_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "OVERHAUL_ID", OVERHAUL_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "DOC_NO", DOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "DOC_DATE", DOC_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USABLE_DATE_FROM", USABLE_DATE_FROM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USABLE_DATE_TO", USABLE_DATE_TO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "INCREASE_AGE_FROM", INCREASE_AGE_FROM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "INCREASE_AGE_TO", INCREASE_AGE_TO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "COST_FROM", COST_FROM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "COST_TO", COST_TO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "REMARK", REMARK) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USER_NAME", USER_NAME) Then GoTo BEFORE_EXIT

mServiceName = "E5_UpdAdjOverhaul"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   If Trim$(sDataThai) <> "" Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   Else
     Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & "เลขที่บันทึกข้อความ จน.1 ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sMsgThai) > 0 Then
      gDetail = sData
      MsgBox sMsgThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function


'Private Sub mskDate_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'Dim sDoc As String
'Dim sDate As String
'Dim errcode As Long
'
'If KeyCode = vbKeyReturn Then
'   If mScreenMasterMode.Mode = Initial Then
'      If Trim$(txtDocNo.Text) = "" Then
'         'SendKeys "{TAB}"
'      Else
'         If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
'            GoTo BEFORE_EXIT
'         End If
'         If Not ValidateBefGet Then GoTo BEFORE_EXIT
'         sDoc = Trim$(txtDocNo.Text)
'         sDate = Trim$(mskDate(0).Text)
'         Call bSetUI(mScreenMasterMode.Mode)
'         txtDocNo.Text = sDoc
'         mskDate(0).Text = sDate
'         If Not LoadE5_GetAdjOverhaul("E") Then
'            GoTo BEFORE_EXIT
'         End If
'         If Not LoadDataGetOverHaul Then
'            GoTo BEFORE_EXIT
'         End If
'         Call Chk_Enable_Master
'      End If
'   Else
'      'SendKeys "{TAB}"
'   End If
'End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
Dim sTemp As String
If mCArray.ItemCount > 0 Then
   If mScreenMasterMode.Mode = Initial Then
      mScreenMasterMode.Mode = Initial
      Call bSetUI(Initial, False)
      mCArray.Clear
      mCGridEx.Rebind
   End If
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateBefGet() As Boolean
On Error GoTo ErrHandle
ValidateBefGet = False
   
   If txtDocNo.Text = "" Then
      Call GetResMsg(0, "กรุณาระบุบเลขที่จัดทำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Not Validate_Date_MaskEd(mskDate(0), "วันที่จัดทำ", True) Then
'      mLock.UnlockUI
'      If mskDate(0).enabled Then mskDate(0).SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
ValidateBefGet = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBefGet")
   err.Raise gErrhandler.LastErrNo, "ValidateBefGet", gErrhandler.LastErrMsg
End Function

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sDoc As String
Dim sDate As String
Dim errcode As Long

If KeyCode = vbKeyReturn Then
   If mScreenMasterMode.Mode = Initial Then
      If Trim$(txtDocNo.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         If Not CheckKeyDown_Permission(cmdSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
         If Not ValidateBefGet Then GoTo BEFORE_EXIT
         sDoc = Trim$(txtDocNo.Text)
         sDate = Trim$(mskDate(0).Text)
         Call bSetUI(mScreenMasterMode.Mode)
         txtDocNo.Text = sDoc
         mskDate(0).Text = sDate
         If Not LoadE5_GetAdjOverhaul("E") Then
            GoTo BEFORE_EXIT
         End If
         If Not LoadDataGetOverHaul Then
            GoTo BEFORE_EXIT
         End If
         Call Chk_Enable_Master
      End If
   Else
      'SendKeys "{TAB}"
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
