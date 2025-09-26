VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD08 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8790
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8790
   ScaleWidth      =   12015
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   30
      TabIndex        =   31
      Top             =   -90
      Width           =   11610
      Begin VB.Frame frabutt 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "&H00E0E0E0&"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1700
         Left            =   30
         TabIndex        =   43
         Top             =   120
         Width           =   11475
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   7180
            Style           =   1  'Graphical
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   930
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   10965
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   195
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7180
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin VB.ComboBox cboDis 
            Height          =   315
            Left            =   2055
            TabIndex        =   5
            Top             =   570
            Width           =   2655
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   7180
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   570
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgerYear 
            Height          =   315
            Left            =   2055
            TabIndex        =   2
            Top             =   210
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2055
            TabIndex        =   11
            Top             =   1305
            Width           =   8910
            _ExtentX        =   15716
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
         Begin EMS.SmartTextBox txtP126_Doc_No 
            Height          =   315
            Left            =   2055
            TabIndex        =   8
            Top             =   930
            Width           =   2625
            _ExtentX        =   4630
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   2
            Left            =   5985
            TabIndex        =   9
            Top             =   930
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDoc_No 
            Height          =   315
            Left            =   8685
            TabIndex        =   0
            Top             =   195
            Width           =   2250
            _ExtentX        =   3969
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   0
            Left            =   5985
            TabIndex        =   3
            Top             =   195
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   5985
            TabIndex        =   6
            Top             =   570
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1290
            TabIndex        =   51
            Top             =   1360
            Width           =   720
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วิธีจำหน่าย  "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1170
            TabIndex        =   50
            Top             =   615
            Width           =   840
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26 "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5085
            TabIndex        =   49
            Top             =   990
            Width           =   870
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-26 "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1095
            TabIndex        =   48
            Top             =   990
            Width           =   915
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึก "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5175
            TabIndex        =   47
            Top             =   240
            Width           =   795
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึก "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   7830
            TabIndex        =   46
            Top             =   255
            Width           =   840
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   660
            TabIndex        =   45
            Top             =   270
            Width           =   1350
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จำหน่าย "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5040
            TabIndex        =   44
            Top             =   615
            Width           =   930
         End
      End
      Begin VB.Frame fra_User 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   60
         TabIndex        =   34
         Top             =   6180
         Width           =   11415
         Begin EMS.SmartTextBox txtCreate_DateTime 
            Height          =   315
            Left            =   3930
            TabIndex        =   35
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546"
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
         Begin EMS.SmartTextBox txtUpdate_DateTime 
            Height          =   315
            Left            =   9645
            TabIndex        =   36
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546"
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
         Begin EMS.SmartTextBox txtCreate_User 
            Height          =   315
            Left            =   1050
            TabIndex        =   37
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin EMS.SmartTextBox txtUpdate_User 
            Height          =   315
            Left            =   6675
            TabIndex        =   38
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3210
            TabIndex        =   42
            Top             =   105
            Width           =   690
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   540
            TabIndex        =   41
            Top             =   105
            Width           =   480
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6090
            TabIndex        =   40
            Top             =   105
            Width           =   555
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8850
            TabIndex        =   39
            Top             =   105
            Width           =   765
         End
      End
      Begin VB.Frame fra_2 
         BackColor       =   &H00E8EFE0&
         Height          =   4350
         Left            =   80
         TabIndex        =   32
         Top             =   1830
         Width           =   11450
         Begin EMS.SmartTextBox txtOffEqNo 
            Height          =   315
            Left            =   1395
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   3500
            Width           =   3660
            _ExtentX        =   6456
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
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10105
            TabIndex        =   19
            Top             =   3500
            Width           =   1215
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   10105
            TabIndex        =   20
            Top             =   3860
            Width           =   1215
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   10105
            TabIndex        =   18
            Top             =   3140
            Width           =   1215
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2835
            Left            =   100
            TabIndex        =   12
            Top             =   195
            Width           =   11220
            _ExtentX        =   19791
            _ExtentY        =   5001
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSD08.frx":0000
            FormatStyle(2)  =   "frmEMSSD08.frx":015C
            FormatStyle(3)  =   "frmEMSSD08.frx":020C
            FormatStyle(4)  =   "frmEMSSD08.frx":02C0
            FormatStyle(5)  =   "frmEMSSD08.frx":0398
            FormatStyle(6)  =   "frmEMSSD08.frx":0450
            FormatStyle(7)  =   "frmEMSSD08.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSD08.frx":0550
         End
         Begin EMS.SmartTextBox txtOffEqCode 
            Height          =   315
            Left            =   6060
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   3140
            Width           =   1035
            _ExtentX        =   1826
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
         Begin EMS.SmartTextBox txtOffEqName 
            Height          =   315
            Left            =   7110
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   3140
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOffEqTypeCode 
            Height          =   315
            Left            =   1395
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   3140
            Width           =   1035
            _ExtentX        =   1826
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
         Begin EMS.SmartTextBox txtOffEqTypeName 
            Height          =   315
            Left            =   2445
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   3140
            Width           =   2610
            _ExtentX        =   4604
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   1395
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   3860
            Width           =   1020
            _ExtentX        =   1799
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
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   6060
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   3500
            Width           =   1035
            _ExtentX        =   1826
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   7110
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   3500
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtRemarkDetail 
            Height          =   315
            Left            =   3240
            TabIndex        =   60
            Top             =   3860
            Width           =   6465
            _ExtentX        =   11404
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
            DisableBorderColor=   14737632
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2520
            TabIndex        =   61
            Top             =   3920
            Width           =   720
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขครุภัณฑ์"
            Height          =   195
            Left            =   150
            TabIndex        =   59
            Top             =   3560
            Width           =   1200
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5730
            TabIndex        =   58
            Top             =   3560
            Width           =   300
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   855
            TabIndex        =   54
            Top             =   3920
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   53
            Top             =   3200
            Width           =   1110
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5280
            TabIndex        =   33
            Top             =   3200
            Width           =   750
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   52
         Top             =   6210
         Width           =   11310
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   30
      TabIndex        =   30
      Top             =   6615
      Width           =   11685
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3840
         TabIndex        =   24
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   9000
         TabIndex        =   27
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2520
         TabIndex        =   23
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1260
         TabIndex        =   22
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   21
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10320
         TabIndex        =   29
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdConfirm 
         Caption         =   "ยืนยันการรับของ"
         Height          =   375
         Left            =   5175
         TabIndex        =   25
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton CmdCancel_Confirm 
         Caption         =   "ยกเลิกยืนยันการรับของ"
         Height          =   375
         Left            =   6600
         TabIndex        =   26
         Top             =   45
         Width           =   1815
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10320
         TabIndex        =   28
         Top             =   45
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmEMSSD08"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD08"
Private Const SCREEN_ID = "EMSSD08"
Private Const TITLE_NAME = "บันทึกข้อมูลการจำหน่ายโดยวิธีอื่น"

Private Const CONST_DATE_DOC As Integer = 0
Private Const CONST_DATE_DIS As Integer = 1
Private Const CONST_DATE_P126 As Integer = 2

Private Const CONST_CONFIRM As String = "Y" 'Approve
Private Const CONST_CANCEL As String = "N" '

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

Private mCGridEx  As CGridEX
Private mCArray  As CgrdArray

Private mOffP126ID As String
Private mOffDocNo As String
Private mDocStatus As String
Private mDisDocOrgId As String
Private mBudgetType As String

Private mJN5_DocDate As String

Public Event UnloadForm()

Private mEDocNo As String
Private Type TypeDisPosal
   DISPOSAL_METHOD_ID As String
   DISPOSAL_METHOD_NAME As String
End Type
Private mArDisPosal() As TypeDisPosal
Private mDisPosalIndex As String  ' เก็บ  current ListIndex ของ วิธีจำหน่าย


Private Enum GCOL
   C_ORDER_NO = 0
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   
   C_OFF_EQ_NO
   
   C_QUANTITY
   
   C_REMARK
   
   'Hidden Data
   C_OFF_DISPOSAL_D_ID
   C_JN5_ID
   C_JN5_ORG_ID
   C_JN5_ORG_CODE
   C_JN5_ORG_SUBCODE
   C_JN5_ORG_NAME
   C_JN5_BUDGET_TYPE
   C_JN5_DOC_NO
   C_JN5_DOC_DATE
   C_JN5_BUDGET_YEAR
   C_JN5_FLAG_YEARLY
   C_JN5_D_ID
   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   
   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE
   
   C_OFF_EQ_ID
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_SERIAL_NO
   
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   
   C_UNIT_PRICE
   
   C_LAST_SALES_PRICE
   C_CURRENT_PRICE
   
   C_PRICE_MIN
   C_PRICE_SALES
   C_PRICE_MIN_DISP
   
   C_P126_CUT_DEPREC_ID
   
   C_CANCEL_ANN_FLAG_DISP
   C_CANCEL_ANN_FLAG_D
   C_CANCEL_ANN_REASON_D
   
   C_FIX_PRICE_FLAG
   C_DENY_FLAG

   C_COUNT
End Enum

'############# สำหรับ popup จน 5 #####################################
Private Enum JN5_COL
   C_CHECKBOX = 0
   
   C_BUDGET_YEAR
   C_DOC_NO
   C_DOC_DATE_DISP
   
   C_OFF_EQ_MAKE_CODE
   C_OFF_EQ_MAKE_NAME
   
   C_ASSET_OFF_EQ_CODE
   C_ASSET_OFF_EQ_NAME
   
   C_QUANTITY
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   
   '#-------- Hidden Data ---1
   C_JN5_ID
   C_JN5_D_ID
   C_FLAG_DISPOSAL
   
   C_DOC_DATE

   C_OFF_EQ_ID
   C_OFF_EQ_NO

   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME
   
   C_COUNT
End Enum
'##############################################################

Private mObjectCode As String
Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

Private Sub cboDis_Change()
   On Error GoTo ErrHandle
   
   mCArray.Clear
   mCGridEx.Rebind
   Call ClearData_Detail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Change")
   Err.Raise gErrhandler.LastErrNo, "cboDis_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboDis_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mCArray.Clear
   mCGridEx.Rebind
   Call ClearData_Detail

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDis_LostFocus()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long

   If cboDis.listindex = -1 Then
      For i = 0 To UBound(mArDisPosal)
         If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(cboDis.Text) Then
            cboDis.listindex = i
            GoTo BEFORE_EXIT
         End If
      Next
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_LostFocus")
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
   iMode = Add
   dMode = Ready
   Call mCArray.Clear
   Call mCGridEx.Rebind
   
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)
   Call ClearData_Detail
   
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   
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

Private Sub Case_AddData()
   On Error GoTo ErrHandle
   cmdAddDetail.enabled = False
   cmdEditDetail.enabled = True
   cmdDeleteDetail.enabled = True
   'cmdFind(1).enabled = True
   cmdEditDetail.Caption = "บันทึกรายการ"
   cmdDeleteDetail.Caption = "ยกเลิกรายการ"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   Err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim iLastIndex As Integer
   iLastIndex = mCArray.ItemCount

   dMode = Add
   Call SetDetailMode(dMode)

   Call ShowPopUpJN5_ForDisposal
   
   grdData.Row = iLastIndex + 1

   dMode = Ready
   Call SetDetailMode(dMode)
   Call FillDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub ShowPopUpJN5_ForDisposal()
   On Error GoTo ErrHandle
   Dim sSearchOption As String
   Dim sServiceOption As String
   Dim Frm As frmEMSSD06i
   
   Dim sTempArray As CgrdArray
   Set sTempArray = New CgrdArray
   
   Set Frm = New frmEMSSD06i
   
   If cboDis.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วิธีจำหน่าย "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboDis.SetFocus
      GoTo BEFORE_EXIT
   End If
   Frm.lDisposalMethodID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   Frm.ProductType = PRODUCT_TYPE_OFFICE
   
   Frm.show vbModal
   
   If Not Frm.gDialogResult = vbOK Then GoTo BEFORE_EXIT
   If Not Frm.GetGridArray(sTempArray) Then GoTo BEFORE_EXIT
   If Not LoadJN5_ToGrid(sTempArray) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Unload Frm
   If Not Frm Is Nothing Then Set Frm = Nothing
   If Not sTempArray Is Nothing Then Set sTempArray = Nothing
   Exit Sub
ErrHandle:
   Unload Frm
   If Not Frm Is Nothing Then Set Frm = Nothing
   If Not sTempArray Is Nothing Then Set sTempArray = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowDialogSearchDocNo")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadJN5_ToGrid(pArrayAction As CgrdArray) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long, j As Long
   Dim pData(GCOL.C_COUNT - 1) As String
   Dim iSeqNo As Long, lngCountRow As Long
   
   LoadJN5_ToGrid = False
   
   lngCountRow = 0
   iSeqNo = mCArray.ItemCount
   For i = 1 To pArrayAction.ItemCount
      If val(pArrayAction.data(i, JN5_COL.C_CHECKBOX)) = CHK_FALSE Then
         GoTo NEXT_RECORD
      End If
   
      iSeqNo = iSeqNo + 1
      
      pData(GCOL.C_ORDER_NO) = iSeqNo

      pData(GCOL.C_OFF_DISPOSAL_D_ID) = ""

      pData(GCOL.C_JN5_D_ID) = Trim$(pArrayAction(i, JN5_COL.C_JN5_D_ID))
      pData(GCOL.C_JN5_DOC_NO) = Trim$(pArrayAction(i, JN5_COL.C_DOC_NO))
      pData(GCOL.C_JN5_DOC_DATE) = Trim$(pArrayAction(i, JN5_COL.C_DOC_DATE))

      pData(GCOL.C_OFF_EQ_MAKE_ID) = ""
      pData(GCOL.C_OFF_EQ_MAKE_CODE) = Trim$(pArrayAction(i, JN5_COL.C_OFF_EQ_MAKE_CODE))
      pData(GCOL.C_OFF_EQ_MAKE_NAME) = Trim$(pArrayAction(i, JN5_COL.C_OFF_EQ_MAKE_NAME))

      pData(GCOL.C_ASSET_OFF_EQ_CODE) = Trim$(pArrayAction(i, JN5_COL.C_ASSET_OFF_EQ_CODE))
      pData(GCOL.C_ASSET_OFF_EQ_NAME) = Trim$(pArrayAction(i, JN5_COL.C_ASSET_OFF_EQ_NAME))

      pData(GCOL.C_QUANTITY) = Format_Number(Trim$(pArrayAction(i, JN5_COL.C_QUANTITY)), 0, True)
      pData(GCOL.C_CURRENT_PRICE) = Format_Number(Trim$(pArrayAction(i, JN5_COL.C_CURRENT_PRICE)), 2, True)
      pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(Trim$(pArrayAction(i, JN5_COL.C_LAST_SALES_PRICE)), 2, True)
      
      pData(GCOL.C_OFF_EQ_TYPE_CODE) = pArrayAction(i, JN5_COL.C_OFF_EQ_TYPE_CODE)
      pData(GCOL.C_OFF_EQ_TYPE_NAME) = pArrayAction(i, JN5_COL.C_OFF_EQ_TYPE_NAME)
      
      pData(GCOL.C_OFF_EQ_ID) = pArrayAction(i, JN5_COL.C_OFF_EQ_ID)
      pData(GCOL.C_OFF_EQ_NO) = pArrayAction(i, JN5_COL.C_OFF_EQ_NO)

      pData(GCOL.C_PRICE_MIN) = "0.00"
      pData(GCOL.C_PRICE_SALES) = "0.00"
      
      If pData(GCOL.C_JN5_DOC_DATE) <> "" Then
         mJN5_DocDate = pData(GCOL.C_JN5_DOC_DATE)
      End If
      
      'ไม่พบ เอกสารซ้ำ
      If mCArray.FindItem(GCOL.C_JN5_D_ID, pData(GCOL.C_JN5_D_ID)) = 0 Then
         mCArray.Add pData
      End If

NEXT_RECORD:
   Next i
   
   mCGridEx.Rebind
   LoadJN5_ToGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadJN5_ToGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadJN5_ToGrid", gErrhandler.LastErrMsg
End Function


Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean


   If iMode = Edit Then
      
      Call mCArray.Clear
      Call mCGridEx.Rebind
      Call ClearData_Detail
      
      txtDoc_No.Text = mEDocNo
      If Not LoadData() Then GoTo BEFORE_EXIT
      Call FillDetail
      
      iMode = Ready
      dMode = Initial
      
   ElseIf iMode = Add Then
 
      Call mCArray.Clear
      Call mCGridEx.Rebind
      Call ClearData_Detail
      
      txtDoc_No.Text = ""
      
      iMode = Initial
      dMode = Initial
      
   End If
   
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   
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

Private Sub CmdCancel_Confirm_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sDocNo As String
   
   If MsgBox("ต้องการยกเลิกปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not CancelOffEqStatus Then GoTo BEFORE_EXIT
   
   sDocNo = Trim$(txtDoc_No.Text)
   
   Call mCArray.Clear
   Call mCGridEx.Rebind
   Call ClearData_Detail
   
   txtDoc_No.Text = sDocNo
   If Not LoadData() Then GoTo BEFORE_EXIT
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)
   Call FillDetail
   
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdCancel_Confirm_Click")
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
   Dim sDocNo As String
   
   If MsgBox("ต้องการปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmToDB() Then GoTo BEFORE_EXIT
   
   sDocNo = Trim$(txtDoc_No.Text)
   
   Call mCArray.Clear
   Call mCGridEx.Rebind
   Call ClearData_Detail
   
   txtDoc_No.Text = sDocNo
   If Not LoadData() Then GoTo BEFORE_EXIT
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)
   Call FillDetail
   
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   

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

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(MskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   MskDate(Index).SetFocus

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

Private Sub Chk_Enable_Cmd_Detail()
   On Error GoTo ErrHandle

   cmdAddDetail.enabled = True

   If grdData.ItemCount > 0 Then
      cmdEditDetail.enabled = True
      cmdDeleteDetail.enabled = True
   Else
      cmdEditDetail.enabled = False
      cmdDeleteDetail.enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd_Detail")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   iMode = Initial
   dMode = Initial
   Call bSetUI(iMode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   txtDoc_No.Text = ""
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus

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

Private Sub cmdDeleteDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim iRow As Long

   '************** Mode add **********
   If dMode = Add Then
      cmdEditDetail.Caption = "แก้ไขรายการ"
      cmdDeleteDetail.Caption = "ลบรายการ"
      Call ClearData_Detail
      Call FillDetail
      cmdSave.enabled = True
      cmdCancel.enabled = True
      dMode = Initial
      mLock.UnlockUI
      If grdData.enabled Then grdData.SetFocus
      GoTo BEFORE_EXIT
   End If

   '************** Mode Delete **********
   If grdData.Row > 0 Then
      If mCArray.ItemCount > 0 Then
         iRow = grdData.Row
         If MsgBox(GetMsg(Delete_Data_Confirm, "ครุภัณฑ์สำนักงาน " & txtOffEqNo.Text & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         mCArray.Remove grdData.RowIndex(grdData.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdData.ItemCount <> 0 Then
            grdData.Row = iRow
         End If
         Call Chk_Enable_Cmd_Detail
         Call ClearData_Detail
         Call FillDetail
         mLock.UnlockUI
         If grdData.enabled Then grdData.SetFocus
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListOrderSeq()
   On Error GoTo ErrHandle
   Dim i As Long

   For i = 1 To mCArray.ItemCount
      mCArray.data(i, GCOL.C_ORDER_NO) = i
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   iMode = Edit
   dMode = Initial
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)
   
   Call Chk_Enable_Cmd_Detail
   Call FillDetail
   mEDocNo = Trim$(txtDoc_No.Text)
   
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

Private Sub FillDetail()
   On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   txtOffEqCode.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_ASSET_OFF_EQ_CODE))
   txtOffEqName.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_ASSET_OFF_EQ_NAME))

   txtOffEqTypeCode.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_OFF_EQ_TYPE_CODE))
   txtOffEqTypeName.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_OFF_EQ_TYPE_NAME))
   
   txtOffEqNo.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_OFF_EQ_NO))
   
   txtMakeCode.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_OFF_EQ_MAKE_CODE))
   txtMakeName.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_OFF_EQ_MAKE_NAME))
   
   txtQuantity.Text = Format_Number(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_QUANTITY), 0, True)

   txtRemarkDetail.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), GCOL.C_REMARK))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
   On Error GoTo ErrHandle
   txtOffEqCode.Text = ""
   txtOffEqName.Text = ""
   txtOffEqTypeCode.Text = ""
   txtOffEqTypeName.Text = ""
   txtOffEqNo.Text = ""
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtQuantity.Text = ""
   txtRemarkDetail.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, Optional ByVal blnFind As Boolean = True)
   On Error GoTo ErrHandle

   cmdAddDetail.enabled = EnabledCmdAdd
   If Not blnLock Then
      cmdDeleteDetail.enabled = False
      cmdEditDetail.enabled = False
      'cmdFind(1).enabled = False
   Else
      cmdDeleteDetail.enabled = True
      cmdEditDetail.enabled = True
      'cmdFind(1).enabled = blnFind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   Err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
   On Error GoTo ErrHandle
   Validate_Detail = False
   Dim dblPrice As Double

'   If blncmdAdd Then
'      If mCArray.FindItem(CONST_PART_CODE, Trim$(txtOffEqTypeCode.Text)) <> 0 Then
'         Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขพุสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         'If cmdFind(1).enabled Then cmdFind(1).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

   Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   
   'Just In Case
   'ปกติปุ่ม แก้ไขรายการ ไม่แสดงในโหมดอื่นอยู่แล้ว
   If iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT
   
   If Not UpdateDetailData Then GoTo BEFORE_EXIT
   
   grdData.Row = iRow
   Call mCGridEx.RefreshRowIndex(iRow)
   Call FillDetail
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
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

Private Sub cmdFind_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
      Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
      
      mLock.UnlockUI
      If txtDoc_No.enabled Then txtDoc_No.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateDisPosalMethod() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim sMethod_Name  As String
   ValidateDisPosalMethod = False
   If cboDis.listindex = -1 Then
      sMethod_Name = Trim$(cboDis.Text)
      If Trim$(cboDis.Text) = "" Then
         Call GetResMsg(0, GetMsg(Require_Data_Combo, "วิธีจำหน่ายก่อน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboDis.enabled Then cboDis.SetFocus
         GoTo BEFORE_EXIT
      Else
         If UBound(mArDisPosal) > -1 Then
            For i = 0 To UBound(mArDisPosal)
               If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(sMethod_Name) Then
                  cboDis.listindex = i
                  ValidateDisPosalMethod = True
                  GoTo BEFORE_EXIT
               End If
            Next
         End If
         Call GetResMsg(0, GetMsg(Invalid_Data, "วิธีจำหน่าย", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboDis.enabled Then cboDis.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      cboDis.Text = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_NAME)
   End If
   ValidateDisPosalMethod = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDisPosalMethod")
   Err.Raise gErrhandler.LastErrNo, "ValidateDisPosalMethod", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo()
   On Error GoTo ErrHandle
   Dim blnNotEditData As Boolean
   Dim s_BUDGET_YEAR As String, s_DOC_NO As String
   Dim s_DOC_DATE As String, s_DISPOSAL_ID As String
   Dim s_CREATE_USER As String, s_CREATE_DATETIME As String
   Dim s_UPDATE_USER As String, s_UPDATE_DATETIME As String
   Dim s_P126_ID As String
   Dim errcode As Long
   Dim FrmPopUp As frmEMSSD08i
   Set FrmPopUp = New frmEMSSD08i
'   FrmPopUp.gDISPOSAL_METHOD_ID = "0"
'   FrmPopUp.gOtherDis = True
   Load FrmPopUp
   FrmPopUp.show vbModal
   If FrmPopUp.DialogResult = vbCancel Then GoTo BEFORE_EXIT
   
   s_DOC_NO = FrmPopUp.gDOC_NO
   s_P126_ID = FrmPopUp.gP126_ID
      
   Unload FrmPopUp
      
   txtDoc_No.Text = s_DOC_NO
   mOffDocNo = Trim$(txtDoc_No.Text)
   mOffP126ID = Trim$(s_P126_ID)
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
      
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)
   Call FillDetail
      
BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Dim sTempDate1 As String
   Dim sTempDate2 As String
   Validate_Master = False
   If Trim$(txtDoc_No.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDoc_No.enabled Then txtDoc_No.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Year(txtBudgerYear, True) Then
      mLock.UnlockUI
      txtBudgerYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If MskDate(CONST_DATE_DOC).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(CONST_DATE_DOC).enabled Then MskDate(CONST_DATE_DOC).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(MskDate(CONST_DATE_DOC), "วันที่บันทึก", True) Then
         mLock.UnlockUI
         If MskDate(CONST_DATE_DOC).enabled Then MskDate(CONST_DATE_DOC).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not ValidateDisPosalMethod Then GoTo BEFORE_EXIT
   If MskDate(CONST_DATE_DIS).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(CONST_DATE_DIS).enabled Then MskDate(CONST_DATE_DIS).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date(MskDate(CONST_DATE_DIS).Text, True, , "วันที่จำหน่าย", , False) Then
         mLock.UnlockUI
         If MskDate(CONST_DATE_DIS).enabled Then MskDate(CONST_DATE_DIS).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtP126_Doc_No.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtP126_Doc_No.enabled Then txtP126_Doc_No.SetFocus
      GoTo BEFORE_EXIT
   End If
   If MskDate(CONST_DATE_P126).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(CONST_DATE_P126).enabled Then MskDate(CONST_DATE_P126).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(MskDate(CONST_DATE_P126), "วันที่ พ.1-26", False) Then
         mLock.UnlockUI
         If MskDate(CONST_DATE_P126).enabled Then MskDate(CONST_DATE_P126).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   sTempDate1 = DateDMY2YMD(MskDate(CONST_DATE_DIS).Text)
   sTempDate1 = Replace(sTempDate1, "-", "")
      
   sTempDate2 = DateDMY2YMD(MskDate(CONST_DATE_P126).Text)
   sTempDate2 = Replace(sTempDate2, "-", "")
      
   If val(sTempDate2) < val(sTempDate1) Then
      Call GetResMsg(0, "วันที่จำหน่ายต้องไม่น้อยกว่าวันที่ พ.1-26", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(CONST_DATE_P126).enabled Then MskDate(CONST_DATE_P126).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not CheckDataInGrid Then GoTo BEFORE_EXIT
   Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function ValidateDisMethodIDinGrid() As Boolean
   On Error GoTo ErrHandle
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDisMethodIDinGrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateDisMethodIDinGrid", gErrhandler.LastErrMsg
End Function

Private Function CheckDataInGrid() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim sTempSaveDate As String
   Dim sTempPayDate As String
   Dim sTempP126Date As String
   Dim sTempJN5Date As String
   CheckDataInGrid = False
   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดครุภัณฑ์สำนักงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   For i = 1 To mCArray.ItemCount
      sTempSaveDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
      sTempPayDate = Replace(DateDMY2YMD(MskDate(1).Text), "-", "")
      sTempP126Date = Replace(DateDMY2YMD(MskDate(2).Text), "-", "")
      sTempJN5Date = Replace(DateDMY2YMD(mCArray.data(i, GCOL.C_JN5_DOC_DATE)), "-", "")

      If val(sTempJN5Date) > val(sTempSaveDate) Then
         Call GetResMsg(0, "วันที่บันทึก ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If

      If val(sTempJN5Date) > val(sTempPayDate) Then
         Call GetResMsg(0, "วันที่จำหน่าย ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(1).enabled Then MskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If

      If val(sTempJN5Date) > val(sTempP126Date) Then
         Call GetResMsg(0, "วันที่พ.1-26 ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(2).enabled Then MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
   Next
      
   CheckDataInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long
   Dim blnNotEditData As Boolean
   If Not Validate_Master Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   
   Call mCArray.Clear
   Call mCGridEx.Rebind
   Call ClearData_Detail
   
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetail

   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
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
   
   Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
   
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call Refresh_Tab_Control(Me)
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
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSSD08 Is Nothing Then Set frmEMSSD08 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   
   iMode = Initial
   dMode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call InitGrid
   If Not LoadData_DisPosal Then Call CHECK_ENABLED_UI(Me, False, cmdExit.name): GoTo BEFORE_EXIT
   
   Call SetMode(Me, iMode)
   Call bSetUI(iMode)
   Call SetDetailMode(dMode)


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

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = mObjectCode
   
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind.tag = gE8_CMD_SERACH
   cmdConfirm.tag = gE8_CMD_CONFIRM
   CmdCancel_Confirm.tag = gE8_CMD_CANCEL_CONFIRM
   
   Call SetTagPermission(Me, mObjectCode, True)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub SETUI()
   On Error GoTo ErrHandle
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   
   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter) 'C_ORDER_NO
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 5, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 5, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำนักงาน", 7, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'C_QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignRight) 'C_QUANTITY

   m_TotalWidth = 25
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   grdData.AllowDelete = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         grdData.enabled = True
         mOffP126ID = ""
         
         cmdConfirm.Visible = False
         cmdConfirm.enabled = False
         CmdCancel_Confirm.Visible = False
         CmdCancel_Confirm.enabled = False
            
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.tag = ""
               If UI.name <> txtDoc_No.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
               UI.listindex = -1
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.name = "MskDate" Then
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdSearch.name Then
                  UI.enabled = cBoolTag(UI.tag)  'True
               ElseIf UI.name = cmdExit.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  UI.enabled = cBoolTag(UI.tag)  'True
               Else
                  UI.enabled = False
               End If
            End If
         Next
            
      Case Enum_ScrMode.Add
         grdData.enabled = True
         cmdConfirm.Visible = False
         cmdConfirm.enabled = False
         CmdCancel_Confirm.Visible = False
         CmdCancel_Confirm.enabled = False
            
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And UI.name <> txtOffEqCode.name And UI.name <> txtOffEqName.name And UI.name <> txtOffEqTypeName.name And UI.name <> txtOffEqTypeCode.name Then
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
                  UI.BackColor = COLOR_ENABLED_TEXT
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
               UI.listindex = -1
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = "MskDate" Then
                  UI.enabled = True
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            End If
         Next
            
      Case Enum_ScrMode.Edit
         grdData.enabled = True
         cmdConfirm.Visible = False
         cmdConfirm.enabled = False
         CmdCancel_Confirm.Visible = False
         CmdCancel_Confirm.enabled = False
            
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And UI.name <> txtOffEqCode.name And UI.name <> txtOffEqName.name And UI.name <> txtOffEqTypeName.name And UI.name <> txtOffEqTypeCode.name And UI.name <> txtBudgerYear.name Then
                     
                  UI.Locked = False
                  UI.TabStop = True
   
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.BackColor = COLOR_DISABLED_TEXT
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = "MskDate" Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                     UI.enabled = False
               Else
                  UI.enabled = False
               End If
            End If
         Next
         
        Case Enum_ScrMode.Ready
         grdData.enabled = True
         cmdConfirm.Visible = True
         CmdCancel_Confirm.Visible = True
         
         If mDocStatus = CONST_CONFIRM Then
            cmdEdit.enabled = False
            cmdDelete.enabled = False
            cmdConfirm.enabled = False
            CmdCancel_Confirm.enabled = cBoolTag(CmdCancel_Confirm.tag)
         ElseIf mDocStatus = CONST_CANCEL Then
            cmdConfirm.enabled = cBoolTag(cmdConfirm.tag)
            CmdCancel_Confirm.enabled = False
         Else
            cmdConfirm.enabled = False
            CmdCancel_Confirm.enabled = False
         End If
            
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDoc_No.name Then
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = "cmdFind" Then
                  UI.enabled = cBoolTag(UI.tag)  'True
               ElseIf UI.name = "cmdDate" Then
                  UI.enabled = False
               End If
            End If
         Next
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub grdData_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If dMode <> Add Then
      Call FillDetail
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If dMode <> Add Then
      Call FillDetail
   End If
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

Private Sub mskDate_GotFocus(Index As Integer)
   On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_Change()
   On Error GoTo ErrHandle
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   
      iMode = Initial
      dMode = Initial
      
      Call SetMode(Me, iMode)
      Call bSetUI(iMode)
      Call SetDetailMode(dMode)
      
      If mCArray.ItemCount > 0 Then
         Call mCArray.Clear
         Call mCGridEx.Rebind
         Call ClearData_Detail
      End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_No)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim sCode As String
   Dim errcode As Long
   If KeyCode = vbKeyReturn Then
      If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
      If iMode = Initial Then
         If Trim$(txtDoc_No.Text) <> "" Then
            mOffDocNo = Trim$(txtDoc_No.Text)
            If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
               Call ShowMsgbox_NoPermission(TITLE_NAME)
               GoTo BEFORE_EXIT
            End If
            
            If Not LoadData() Then GoTo BEFORE_EXIT
            
            iMode = Ready
            dMode = Initial
            
            Call SetMode(Me, iMode)
            Call bSetUI(iMode)
            Call SetDetailMode(dMode)
            
            Call FillDetail
            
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_Doc_No_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtP126_Doc_No)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_Doc_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReMark_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRemark)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReMark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Insert_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim i As Long
   Dim lngRowCount As Long
   Dim mServiceName As String
   
   Dim in_Org_ID As String
   Dim in_BUDGET_EQUIP_TYPE As String
   Dim in_DISPOSAL_METHOD_ID As String
   Dim in_DOC_NO As String
   Dim in_DOC_DATE As String
   Dim in_BUDGET_YEAR As String
   Dim in_P126_DOC_NO As String
   Dim in_P126_DOC_DATE As String
   Dim in_P126_REMARK As String
   Dim in_USER_NAME As String
   Dim in_DISPOSAL_DATE As String
   Dim in_JN5_D_ID As String
   Dim In_OFF_EQ_ID As String
   Dim in_DOH_ID As String
   Dim in_REMARK_D As String
   Dim sDetailThai As String
   
   Insert_ToDB = False
   lngSin = gSaSc.SASDAlloc
   mServiceName = "E13_InsOffOtherDisposal"
   
   in_Org_ID = gUser.ORG_ID
   in_BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   in_DOC_NO = Trim$(txtDoc_No.Text)
   in_DOC_DATE = DateDMY2YMD(MskDate(CONST_DATE_DOC).Text)
   in_BUDGET_YEAR = Trim$(txtBudgerYear.Text)
   in_P126_DOC_NO = Trim$(txtP126_Doc_No.Text)
   in_P126_REMARK = Trim$(txtRemark.Text)
   in_DISPOSAL_DATE = DateDMY2YMD(MskDate(CONST_DATE_DIS).Text)
   If MskDate(CONST_DATE_P126).Text <> gConstMskDate Then
      in_P126_DOC_DATE = DateDMY2YMD(MskDate(CONST_DATE_P126).Text)
   End If
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", in_P126_DOC_NO) Then GoTo BEFORE_EXIT
   If Trim$(in_P126_DOC_DATE) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_REMARK", in_P126_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
     
   lngRowCount = mCArray.ItemCount
      
   If Not modUtil.SASDAddVarPipe(gSaSc, lngSin, "JN5_D_ID", mCArray, GCOL.C_JN5_D_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, lngSin, "OFF_EQ_ID", mCArray, GCOL.C_OFF_EQ_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, lngSin, "REMARK", mCArray, GCOL.C_REMARK) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, lngSin, "REC_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mOffP126ID = SASDGetValue(gSaSc, lngSout, "OFF_P126_ID")
   
   Insert_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   
   Dim in_DISPOSAL_ID As String
   Dim in_P126_ID As String
   
   Dim mServiceName As String
   Delete_ToDB = False
   
   lngSin = gSaSc.SASDAlloc
   
   mServiceName = "E13_DelOffOtherDisposal"
   
   in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
   in_P126_ID = Trim$(txtP126_Doc_No.tag)
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Delete_ToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function UpdateDetailData() As Boolean
On Error GoTo ErrHandle

   Dim iRow As Long
   
   iRow = grdData.RowIndex(grdData.Row)
   
   mCArray(iRow, GCOL.C_REMARK) = Trim$(txtRemarkDetail.Text)
      
   mCGridEx.RefreshRowIndex iRow
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDetailData")
   Err.Raise gErrhandler.LastErrNo, "UpdateDetailData", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim i As Long
   Dim lngRowCount As Long
   Dim mServiceName As String
   
   Dim in_Org_ID As String
   Dim in_BUDGET_EQUIP_TYPE As String
   Dim in_DISPOSAL_METHOD_ID As String
   Dim in_DOC_NO As String
   Dim in_OFF_DISPOSAL_ID As String
   Dim in_DOC_DATE As String
   Dim in_BUDGET_YEAR As String
   Dim in_P126_DOC_NO As String
   Dim in_P126_ID As String
   Dim in_P126_DOC_DATE As String
   Dim in_P126_REMARK As String
   Dim in_USER_NAME As String
   Dim in_DISPOSAL_DATE As String
   Dim in_JN5_D_ID As String
   Dim In_OFF_EQ_ID As String
   Dim in_DOH_ID As String
   Dim in_REMARK_D As String
   Dim sDetailThai As String
   
   Update_ToDB = False
   lngSin = gSaSc.SASDAlloc
   mServiceName = "E13_UpdOffOtherDisposal"
   
   
   in_Org_ID = gUser.ORG_ID
   in_BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   in_DOC_NO = Trim$(txtDoc_No.Text)
   in_OFF_DISPOSAL_ID = Trim$(txtDoc_No.tag)
   in_DOC_DATE = DateDMY2YMD(MskDate(CONST_DATE_DOC).Text)
   in_BUDGET_YEAR = Trim$(txtBudgerYear.Text)
   in_P126_DOC_NO = Trim$(txtP126_Doc_No.Text)
   in_P126_ID = Trim$(txtP126_Doc_No.tag)
   in_P126_REMARK = Trim$(txtRemark.Text)
   in_DISPOSAL_DATE = DateDMY2YMD(MskDate(CONST_DATE_DIS).Text)
   If MskDate(CONST_DATE_P126).Text <> gConstMskDate Then
      in_P126_DOC_DATE = DateDMY2YMD(MskDate(CONST_DATE_P126).Text)
   End If
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", in_OFF_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", in_P126_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
   
   If Trim$(in_P126_DOC_DATE) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_REMARK", in_P126_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
     
   lngRowCount = mCArray.ItemCount
      
   If Not modUtil.SASDAddVarPipe(gSaSc, lngSin, "OFF_DISPOSAL_D_ID", mCArray, GCOL.C_OFF_DISPOSAL_D_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, lngSin, "JN5_D_ID", mCArray, GCOL.C_JN5_D_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, lngSin, "OFF_EQ_ID", mCArray, GCOL.C_OFF_EQ_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, lngSin, "REMARK", mCArray, GCOL.C_REMARK) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, lngSin, "REC_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   Update_ToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long, i As Long
   
   Dim sTemp As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim mServiceName As String
   
   Dim iComm As Integer
   Dim iCommOrder As Integer
   Dim sRoleCode As String
   
   Dim sMethodID As String
   Dim sMethodName As String
   Dim sTmpDate As String
   
   LoadData = False
   mCArray.Clear
   
   
   mServiceName = "E13_GetOffOtherDisposal"
   
   '---------------- In Case of First Query
   If mDisDocOrgId = "" Then
      mDisDocOrgId = gUser.ORG_ID
   End If
   
   mDocStatus = ""
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXCLUDE_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mDisDocOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If mOffP126ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mOffP126ID) Then GoTo BEFORE_EXIT
   ElseIf mOffDocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mOffDocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> OFF_DISPOSAL_ID && DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   
   If mDocStatus <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", mDocStatus) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   txtDoc_No.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   txtDoc_No.tag = SASDGetValue(gSaSc, lngSout, "OFF_DISPOSAL_ID")
   txtBudgerYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   txtP126_Doc_No.Text = SASDGetValue(gSaSc, lngSout, "P126_DOC_NO")
   txtP126_Doc_No.tag = SASDGetValue(gSaSc, lngSout, "OFF_P126_ID")
   
   MskDate(CONST_DATE_DOC).Text = gConstMskDate
   MskDate(CONST_DATE_DIS).Text = gConstMskDate
   MskDate(CONST_DATE_P126).Text = gConstMskDate
   
   sTmpDate = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
   If sTmpDate <> "" Then
      MskDate(CONST_DATE_DOC).Text = ThaiDate(sTmpDate, True)
   End If
   
   sTmpDate = SASDGetValue(gSaSc, lngSout, "DISPOSAL_DATE")
   If sTmpDate <> "" Then
      MskDate(CONST_DATE_DIS).Text = ThaiDate(sTmpDate, True)
   End If
   
   sTmpDate = SASDGetValue(gSaSc, lngSout, "P126_DOC_DATE")
   If sTmpDate <> "" Then
      MskDate(CONST_DATE_P126).Text = ThaiDate(sTmpDate, True)
   End If

   txtRemark.Text = SASDGetValue(gSaSc, lngSout, "P126_REMARK")
   
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   
   txtCreate_User.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreate_DateTime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"), False)
   txtUpdate_User.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdate_DateTime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"), False)
   
   sMethodID = SASDGetValue(gSaSc, lngSout, "DISPOSAL_METHOD_ID")
   sMethodName = SASDGetValue(gSaSc, lngSout, "DISPOSAL_METHOD_NAME")
   Call SetMethod(sMethodID, sMethodName)
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   ReDim pData(GCOL.C_COUNT - 1) As String
   Set cls = New clsPipeData
   
   With cls
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_OFF_DISPOSAL_D_ID, "OFF_DISPOSAL_D_ID")
      Call .SetValue(GCOL.C_JN5_ID, "JN5_ID")
      Call .SetValue(GCOL.C_JN5_ORG_ID, "JN5_ORG_ID")
      Call .SetValue(GCOL.C_JN5_ORG_CODE, "JN5_ORG_CODE")
      Call .SetValue(GCOL.C_JN5_ORG_SUBCODE, "JN5_ORG_SUBCODE")
      Call .SetValue(GCOL.C_JN5_ORG_NAME, "JN5_ORG_NAME")
      Call .SetValue(GCOL.C_JN5_BUDGET_TYPE, "JN5_BUDGET_TYPE")
      Call .SetValue(GCOL.C_JN5_DOC_NO, "JN5_DOC_NO")
      Call .SetValue(GCOL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
      Call .SetValue(GCOL.C_JN5_BUDGET_YEAR, "JN5_BUDGET_YEAR")
      Call .SetValue(GCOL.C_JN5_FLAG_YEARLY, "JN5_FLAG_YEARLY")
      Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
      Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
      Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(GCOL.C_PRICE_MIN, "PRICE_MIN")
      Call .SetValue(GCOL.C_PRICE_SALES, "PRICE_SALES")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_P126_CUT_DEPREC_ID, "P126_CUT_DEPREC_ID")
      Call .SetValue(GCOL.C_CANCEL_ANN_FLAG_D, "CANCEL_ANN_FLAG_D")
      Call .SetValue(GCOL.C_CANCEL_ANN_REASON_D, "CANCEL_ANN_REASON_D")
      Call .SetValue(GCOL.C_FIX_PRICE_FLAG, "FIX_PRICE_FLAG")
      Call .SetValue(GCOL.C_DENY_FLAG, "DENY_FLAG")

      For i = 1 To lngRowCount
         
         pData(GCOL.C_ORDER_NO) = i
         
         pData(GCOL.C_OFF_DISPOSAL_D_ID) = .GetValue(GCOL.C_OFF_DISPOSAL_D_ID)
         pData(GCOL.C_JN5_ID) = .GetValue(GCOL.C_JN5_ID)
         pData(GCOL.C_JN5_ORG_ID) = .GetValue(GCOL.C_JN5_ORG_ID)
         pData(GCOL.C_JN5_ORG_CODE) = .GetValue(GCOL.C_JN5_ORG_CODE)
         pData(GCOL.C_JN5_ORG_SUBCODE) = .GetValue(GCOL.C_JN5_ORG_SUBCODE)
         pData(GCOL.C_JN5_ORG_NAME) = .GetValue(GCOL.C_JN5_ORG_NAME)
         pData(GCOL.C_JN5_BUDGET_TYPE) = .GetValue(GCOL.C_JN5_BUDGET_TYPE)
         pData(GCOL.C_JN5_DOC_NO) = .GetValue(GCOL.C_JN5_DOC_NO)
         pData(GCOL.C_JN5_DOC_DATE) = .GetValue(GCOL.C_JN5_DOC_DATE)
         pData(GCOL.C_JN5_BUDGET_YEAR) = .GetValue(GCOL.C_JN5_BUDGET_YEAR)
         pData(GCOL.C_JN5_FLAG_YEARLY) = .GetValue(GCOL.C_JN5_FLAG_YEARLY)
         pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
         pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         pData(GCOL.C_UNIT_PRICE) = .GetValue(GCOL.C_UNIT_PRICE)
         
         pData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(.GetValue(GCOL.C_LAST_SALES_PRICE))
         pData(GCOL.C_CURRENT_PRICE) = Format_Number(.GetValue(GCOL.C_CURRENT_PRICE))
         '---
         pData(GCOL.C_PRICE_MIN) = .GetValue(GCOL.C_PRICE_MIN)
         pData(GCOL.C_PRICE_MIN_DISP) = Format_Number(pData(GCOL.C_PRICE_MIN))
         '---
         pData(GCOL.C_PRICE_SALES) = Format_Number(.GetValue(GCOL.C_PRICE_SALES))
         
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         pData(GCOL.C_CANCEL_ANN_FLAG_D) = .GetValue(GCOL.C_CANCEL_ANN_FLAG_D)
         pData(GCOL.C_CANCEL_ANN_REASON_D) = .GetValue(GCOL.C_CANCEL_ANN_REASON_D)
         pData(GCOL.C_FIX_PRICE_FLAG) = .GetValue(GCOL.C_FIX_PRICE_FLAG)
         pData(GCOL.C_DENY_FLAG) = .GetValue(GCOL.C_DENY_FLAG)

         mCArray.Add pData
      
      Next i
   
   End With
      
   mCGridEx.Rebind
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetMethod(ByVal sMethodID As String, ByVal sMethodName As String)
   On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To UBound(mArDisPosal)
      If Trim$(mArDisPosal(i).DISPOSAL_METHOD_ID) = Trim$(sMethodID) Then
         cboDis.listindex = i
         Exit Sub
      End If
   Next
   cboDis.Text = sMethodName
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMethod")
   Err.Raise gErrhandler.LastErrNo, "SetMethod", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim bMasterAddMode As Boolean: bMasterAddMode = (iMode = Add)
   Dim bGridNotEmpty As Boolean: bGridNotEmpty = (mCArray.ItemCount > 0)

   Select Case enScrMode
   
      Case Enum_ScrMode.Initial
            
         '--- Buttons ----
         cmdAddDetail.Visible = True: cmdAddDetail.enabled = False
         cmdEditDetail.Visible = True: cmdEditDetail.enabled = False
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.enabled = False
         
      Case Enum_ScrMode.Ready
         '--- Buttons ----
         cmdAddDetail.Visible = True: cmdAddDetail.enabled = True
         cmdEditDetail.Visible = True: cmdEditDetail.enabled = bGridNotEmpty
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.enabled = bGridNotEmpty

      Case Enum_ScrMode.Add
         
         '--- Buttons ----
         cmdAddDetail.Visible = True: cmdAddDetail.enabled = True
         cmdEditDetail.Visible = True: cmdEditDetail.enabled = False
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.enabled = False
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub txtBudgerYear_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtBudgerYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData_DisPosal() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim mServiceName As String, sName As String
   Dim pData() As String
   Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
   Dim i As Long
   LoadData_DisPosal = False
   blnFlag = False
   cboDis.Clear
   sName = "วิธีจำหน่าย"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   mServiceName = "E8_LstDisposalMethod"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(2) As String
   ReDim mArDisPosal(0) As TypeDisPosal
   For i = 0 To Rowcount - 1
      pData(0) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_ID" & "[" & i & "]")
      pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
      
      If Trim$(pData(2)) = FLAG_Y And val(pData(0)) <> val(gConstDISPOSAL_METHOD_ID_1) Then
         If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
            ReDim Preserve mArDisPosal(UBound(mArDisPosal) + 1) As TypeDisPosal
         End If
         
         pData(1) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_NAME" & "[" & i & "]")
         mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_ID = pData(0)
         mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME = pData(1)
         cboDis.AddItem mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME, UBound(mArDisPosal)
         blnFlag = True
      End If
   Next
   If Not blnFlag Then
      Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   LoadData_DisPosal = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_DisPosal")
   Err.Raise gErrhandler.LastErrNo, "LoadData_DisPosal", gErrhandler.LastErrMsg
End Function

Private Function ConfirmToDB() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   Dim InP126_ID As String
   
   InP126_ID = Trim$(txtP126_Doc_No.tag)
   
   ConfirmToDB = False
   lngSin = gSaSc.SASDAlloc
   
   sServiceName = "E13_ApprOffEqStatus"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", InP126_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   ConfirmToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmToDB")
   Err.Raise gErrhandler.LastErrNo, "ConfirmToDB", gErrhandler.LastErrMsg
End Function

Private Function CancelOffEqStatus() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   Dim InP126_ID As String
   
   InP126_ID = Trim$(txtP126_Doc_No.tag)
   lngSin = gSaSc.SASDAlloc
   
   sServiceName = "E13_CancelOffEqStatus"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", InP126_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   CancelOffEqStatus = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelOffEqStatus")
   Err.Raise gErrhandler.LastErrNo, "CancelOffEqStatus", gErrhandler.LastErrMsg
End Function
