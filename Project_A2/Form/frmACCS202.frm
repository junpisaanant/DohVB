VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS202 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8535
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8535
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   2760
      TabIndex        =   82
      Top             =   6720
      Width           =   1905
   End
   Begin VB.CommandButton cmdCancelAppr 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   0
      TabIndex        =   81
      Top             =   6720
      Width           =   1300
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   2535
      Index           =   1
      Left            =   150
      TabIndex        =   26
      Top             =   3870
      Width           =   11280
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดเอกสารอ้างอิงการนำส่งเงิน"
         Height          =   2025
         Left            =   6270
         TabIndex        =   29
         Top             =   240
         Width           =   4965
         Begin GridEX20.GridEX grdDocRef 
            Height          =   1455
            Left            =   90
            TabIndex        =   30
            Top             =   360
            Width           =   4755
            _ExtentX        =   8387
            _ExtentY        =   2566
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
            FormatStyle(1)  =   "frmACCS202.frx":0000
            FormatStyle(2)  =   "frmACCS202.frx":015C
            FormatStyle(3)  =   "frmACCS202.frx":020C
            FormatStyle(4)  =   "frmACCS202.frx":02C0
            FormatStyle(5)  =   "frmACCS202.frx":0398
            FormatStyle(6)  =   "frmACCS202.frx":0450
            FormatStyle(7)  =   "frmACCS202.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS202.frx":0550
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลการนำส่งเงิน"
         Height          =   2025
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Width           =   6075
         Begin GridEX20.GridEX grdSendMoney 
            Height          =   1455
            Left            =   90
            TabIndex        =   28
            Top             =   360
            Width           =   5865
            _ExtentX        =   10345
            _ExtentY        =   2566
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
            FormatStyle(1)  =   "frmACCS202.frx":0728
            FormatStyle(2)  =   "frmACCS202.frx":0884
            FormatStyle(3)  =   "frmACCS202.frx":0934
            FormatStyle(4)  =   "frmACCS202.frx":09E8
            FormatStyle(5)  =   "frmACCS202.frx":0AC0
            FormatStyle(6)  =   "frmACCS202.frx":0B78
            FormatStyle(7)  =   "frmACCS202.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmACCS202.frx":0C78
         End
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   2445
      Index           =   2
      Left            =   90
      TabIndex        =   32
      Top             =   2130
      Width           =   11355
      Begin EMS.ComboSelect cboOfficer 
         Height          =   315
         Left            =   6240
         TabIndex        =   77
         Top             =   660
         Width           =   4350
         _ExtentX        =   7673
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
      Begin EMS.SmartTextBox txtRbWdAmt 
         Height          =   315
         Left            =   1890
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   1020
         Width           =   1800
         _ExtentX        =   3175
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
      Begin EMS.SmartTextBox txtTotSendAmt 
         Height          =   315
         Left            =   1890
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   660
         Width           =   1800
         _ExtentX        =   3175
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
      Begin EMS.SmartTextBox txtRefDocAmt 
         Height          =   315
         Left            =   1890
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   300
         Width           =   1800
         _ExtentX        =   3175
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   7350
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   300
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   6240
         TabIndex        =   34
         Top             =   300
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
      Begin EMS.SmartTextBox txtPosition 
         Height          =   315
         Left            =   6240
         TabIndex        =   35
         Top             =   1020
         Width           =   4350
         _ExtentX        =   7673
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   630
         Left            =   1890
         TabIndex        =   36
         Top             =   1380
         Width           =   8700
         _ExtentX        =   15346
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.Label lblOfficer 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชื่อผู้บันทึกยืนยัน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4980
         TabIndex        =   55
         Top             =   720
         Width           =   1185
      End
      Begin VB.Label Label7 
         BackColor       =   &H00E8EFE0&
         Caption         =   "บาท"
         Height          =   195
         Left            =   3825
         TabIndex        =   48
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label Label6 
         BackColor       =   &H00E8EFE0&
         Caption         =   "บาท"
         Height          =   195
         Left            =   3825
         TabIndex        =   47
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "บาท"
         Height          =   195
         Left            =   3825
         TabIndex        =   46
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จำนวนเงินที่นำส่งเกิน"
         Height          =   255
         Left            =   225
         TabIndex        =   42
         Top             =   1050
         Width           =   1575
      End
      Begin VB.Label Label3 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จำนวนเงินที่นำส่ง"
         Height          =   195
         Left            =   585
         TabIndex        =   41
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จำนวนเงินที่แจ้งหนี้"
         Height          =   195
         Left            =   420
         TabIndex        =   40
         Top             =   360
         Width           =   1380
      End
      Begin VB.Label lblDateApprove 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "วันที่บันทึกยืนยัน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4965
         TabIndex        =   39
         Top             =   360
         Width           =   1200
      End
      Begin VB.Label lblPosition 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ตำแหน่งผู้บันทึกยืนยัน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4575
         TabIndex        =   38
         Top             =   1050
         Width           =   1590
      End
      Begin VB.Label lblRemark 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1125
         TabIndex        =   37
         Top             =   1380
         Width           =   675
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   31
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   0
      TabIndex        =   18
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   16
      Top             =   6720
      Width           =   1300
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6735
      Left            =   0
      TabIndex        =   0
      Top             =   -30
      Width           =   11655
      Begin VB.Frame Frame 
         BackColor       =   &H00E8EFE0&
         Height          =   2355
         Index           =   0
         Left            =   120
         TabIndex        =   2
         Top             =   3900
         Width           =   11415
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   10080
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   540
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   6780
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   540
            Width           =   2115
            _ExtentX        =   3731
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
         Begin EMS.SmartTextBox txtRenter 
            Height          =   315
            Left            =   1935
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   900
            Width           =   3495
            _ExtentX        =   6165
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
         Begin EMS.SmartTextBox txtRefDocNo 
            Height          =   315
            Left            =   6780
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   180
            Width           =   2115
            _ExtentX        =   3731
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
         Begin EMS.SmartTextBox txtRefDocDate 
            Height          =   315
            Left            =   10080
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   180
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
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
         Begin GridEX20.GridEX grdDetail 
            Height          =   885
            Left            =   120
            TabIndex        =   12
            Top             =   1320
            Width           =   11115
            _ExtentX        =   19606
            _ExtentY        =   1561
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
            FormatStyle(1)  =   "frmACCS202.frx":0E50
            FormatStyle(2)  =   "frmACCS202.frx":0FAC
            FormatStyle(3)  =   "frmACCS202.frx":105C
            FormatStyle(4)  =   "frmACCS202.frx":1110
            FormatStyle(5)  =   "frmACCS202.frx":11E8
            FormatStyle(6)  =   "frmACCS202.frx":12A0
            FormatStyle(7)  =   "frmACCS202.frx":1380
            ImageCount      =   0
            PrinterProperties=   "frmACCS202.frx":13A0
         End
         Begin EMS.SmartTextBox txtRentOrg 
            Height          =   315
            Left            =   1935
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   540
            Width           =   3495
            _ExtentX        =   6165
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
         Begin EMS.SmartTextBox txtOrgFullName 
            Height          =   315
            Left            =   1935
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   180
            Width           =   3495
            _ExtentX        =   6165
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
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หน่วยงานผู้ออกใบแจ้งหนี้"
            Height          =   195
            Left            =   90
            TabIndex        =   54
            Top             =   240
            Width           =   1785
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หน่วยงานผู้ให้เช่า"
            Height          =   195
            Left            =   630
            TabIndex        =   52
            Top             =   600
            Width           =   1245
         End
         Begin VB.Label lblBook_Date 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่หนังสือ"
            Height          =   195
            Left            =   9210
            TabIndex        =   25
            Top             =   630
            Width           =   795
         End
         Begin VB.Label lblBook_ID 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่หนังสือ"
            Height          =   195
            Left            =   5865
            TabIndex        =   22
            Top             =   600
            Width           =   840
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่แจ้งหนี้"
            Height          =   195
            Left            =   9180
            TabIndex        =   21
            Top             =   240
            Width           =   825
         End
         Begin VB.Label lblInvoice_ID 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ใบแจ้งหนี้เลขที่"
            Height          =   195
            Left            =   5640
            TabIndex        =   20
            Top             =   240
            Width           =   1065
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้เช่า"
            Height          =   195
            Left            =   1515
            TabIndex        =   19
            Top             =   960
            Width           =   360
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Height          =   1305
         Left            =   120
         TabIndex        =   57
         Top             =   540
         Width           =   11415
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9990
            TabIndex        =   80
            Top             =   660
            Width           =   1305
         End
         Begin VB.CommandButton cmdShowDetail 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9990
            TabIndex        =   76
            Top             =   210
            Width           =   1305
         End
         Begin VB.ComboBox cboOrgRent 
            Height          =   315
            Left            =   1740
            Style           =   2  'Dropdown List
            TabIndex        =   75
            Top             =   540
            Width           =   2205
         End
         Begin VB.CommandButton cmdOrgRent 
            Caption         =   "..."
            Height          =   315
            Left            =   4680
            TabIndex        =   73
            Top             =   540
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2850
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   900
            Width           =   4575
            _ExtentX        =   8070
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   2460
            TabIndex        =   70
            Top             =   900
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1740
            TabIndex        =   69
            Top             =   900
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   9420
            Style           =   1  'Graphical
            TabIndex        =   66
            Top             =   180
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7065
            Style           =   1  'Graphical
            TabIndex        =   65
            Top             =   180
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   5940
            TabIndex        =   63
            Top             =   180
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   3060
            Style           =   2  'Dropdown List
            TabIndex        =   61
            Top             =   180
            Width           =   1905
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1740
            TabIndex        =   59
            Top             =   180
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   8310
            TabIndex        =   64
            Top             =   180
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
         Begin EMS.SmartTextBox txtOrgRentName 
            Height          =   315
            Left            =   5070
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   540
            Width           =   4730
            _ExtentX        =   8334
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
         Begin EMS.SmartTextBox txtRentCode 
            Height          =   315
            Left            =   3960
            TabIndex        =   79
            Top             =   540
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
            MaxLength       =   5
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
         Begin VB.Label lblOrgRent 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            Height          =   195
            Left            =   1305
            TabIndex        =   72
            Top             =   600
            Width           =   360
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ออกใบแจ้งหนี้"
            Height          =   195
            Left            =   585
            TabIndex        =   68
            Top             =   960
            Width           =   1095
         End
         Begin VB.Label lblApproveDateTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            Height          =   195
            Left            =   7770
            TabIndex        =   67
            Top             =   240
            Width           =   495
         End
         Begin VB.Label lblApproveDateFrom 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ยืนยัน"
            Height          =   195
            Left            =   5100
            TabIndex        =   62
            Top             =   240
            Width           =   765
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2580
            TabIndex        =   60
            Top             =   240
            Width           =   465
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าของปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   58
            Top             =   240
            Width           =   1560
         End
      End
      Begin VB.CheckBox ChkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   255
         Left            =   570
         TabIndex        =   50
         Top             =   1830
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1395
         Left            =   120
         TabIndex        =   1
         Top             =   2100
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   2461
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
         FormatStyle(1)  =   "frmACCS202.frx":1578
         FormatStyle(2)  =   "frmACCS202.frx":16D4
         FormatStyle(3)  =   "frmACCS202.frx":1784
         FormatStyle(4)  =   "frmACCS202.frx":1838
         FormatStyle(5)  =   "frmACCS202.frx":1910
         FormatStyle(6)  =   "frmACCS202.frx":19C8
         FormatStyle(7)  =   "frmACCS202.frx":1AA8
         ImageCount      =   0
         PrinterProperties=   "frmACCS202.frx":1AC8
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   3
         Top             =   6210
         Width           =   11415
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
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
            Left            =   6480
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   6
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
            TabIndex        =   7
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
            TabIndex        =   11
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
            TabIndex        =   10
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8595
            TabIndex        =   9
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5760
            TabIndex        =   8
            Top             =   120
            Width           =   675
         End
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   405
         Left            =   120
         TabIndex        =   56
         Top             =   3540
         Width           =   11445
         _ExtentX        =   20188
         _ExtentY        =   714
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
      Begin VB.Label lblCurrentYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณปัจจุบัน "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   14.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   8355
         TabIndex        =   49
         Top             =   150
         Width           =   2235
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   17
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   78
      Top             =   6720
      Width           =   1300
   End
End
Attribute VB_Name = "frmACCS202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS202"
Private Const SCREEN_ID = "ACCS202"
Private Const TITLE_NAME = "การบันทึกยืนยันรายได้ค่าเช่ารอถอนคืน"

Private Const MENU_NAME_0 = "รายละเอียดการแจ้งหนี้"
Private Const MENU_NAME_1 = "รายละเอียดการนำส่งเงิน"
Private Const MENU_NAME_2 = "รายละเอียดการบันทึกยืนยัน"

Private mLock As ClsLockUI
Private mCArray As CgrdArray, mcArray_Detail As CgrdArray, mCArray_SendMoney As CgrdArray, mcArray_DocRef As CgrdArray
Private mCGridEX As CGridEX, mcGridEX_Detail As CGridEX, mCGridEX_SendMoney As CGridEX, mcGridEX_DocRef As CGridEX
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mColle As Collection
Private mColle_Head As Collection
Private mClsJournal As clsAccJournal
Private lngRow As Long
Private bFirstClick As Boolean
Private insJournal As Boolean

Private Enum COL
   C_CHECK = 0
   C_RENTER_CODE
   C_RENTER_FULLNAME
   C_RENT_BUDGET_YEAR
   C_REF_DOC_NO
   C_REF_DOC_AMT
   C_TOT_SEND_AMT
   C_RB_WD_AMT
   C_RB_WD_DATE
   C_RECORDER_NAME
   C_RB_WD_ID
   C_DOC_TYPE
   C_REF_DOC_ID
   C_REF_DOC_DATE
   C_DOC_NO
   C_DOC_DATE
   C_RENTER_ID
   C_RECORDER_POS
   C_REMARK
   C_C_ORG_ID
   C_C_ORG_FULL_NAME
   C_RENT_ORG_ID
   C_RENT_ORG_NAME
   C_REVENUE_TYPE_ID
   C_W_AMT
   C_V_AMT
   C_C_AMT
   C_O_AMT
   C_S_AMT
   C_VAT_AMT
   C_FINE_AMT
   C_TOT_AMT
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Private Enum COL_DETAIL
   C_W_AMT = 0
   C_V_AMT
   C_C_AMT
   C_O_AMT
   C_S_AMT
   C_FINE_AMT
   C_TOT_AMT
   C_COUNT
End Enum

Private Enum COL_SEND_MONEY
   C_PAY_IN_DATE = 0
   C_PAY_IN_NO
   C_GF15_NO
   C_SEND_AMT
   C_S_SEND_ID
   C_REF_DOC_ID
   C_COUNT
End Enum

Private Enum COL_DOC_REF
   C_RCP_DATE
   C_RCP_NO
   C_RCP_AMT
   C_R_SEND_ID
   C_COUNT
End Enum

Private bFromS251 As Boolean
Private mBudgetYear As String
Private mOrgCode As String
Private bFromM201 As Boolean

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pOrgCode(sVal As String)
   mOrgCode = sVal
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

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim pData(COL_DETAIL.C_COUNT) As String
   Dim lng_Row As Long
   Dim i As Long
   Dim int_count As Integer

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If iMode = edit Or iMode = accept Then
      If lngRow > 0 Then
         If Not bFirstClick Then
            GoTo BEFORE_EXIT
         End If
         lng_Row = lngRow
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      lng_Row = grdData.row
   End If
   
   mcArray_Detail.Clear
   '--------------- Tab 1 -------------
   pData(COL_DETAIL.C_W_AMT) = mCArray(lng_Row, COL.C_W_AMT)
   pData(COL_DETAIL.C_V_AMT) = mCArray(lng_Row, COL.C_V_AMT)
   pData(COL_DETAIL.C_C_AMT) = mCArray(lng_Row, COL.C_C_AMT)
   pData(COL_DETAIL.C_O_AMT) = mCArray(lng_Row, COL.C_O_AMT)
   pData(COL_DETAIL.C_S_AMT) = mCArray(lng_Row, COL.C_S_AMT)
   pData(COL_DETAIL.C_FINE_AMT) = mCArray(lng_Row, COL.C_FINE_AMT)
   pData(COL_DETAIL.C_TOT_AMT) = mCArray(lng_Row, COL.C_TOT_AMT)
   mcArray_Detail.Add pData
   mcGridEX_Detail.Rebind
   
   txtOrgFullName.Text = mCArray(lng_Row, COL.C_C_ORG_FULL_NAME)
   txtRentOrg.Text = mCArray(lng_Row, COL.C_RENT_ORG_NAME)
   txtRenter.Text = mCArray(lng_Row, COL.C_RENTER_CODE) & " " & mCArray(lng_Row, COL.C_RENTER_FULLNAME)
   txtRefDocNo.Text = mCArray(lng_Row, COL.C_REF_DOC_NO)
   txtDocNo.Text = mCArray(lng_Row, COL.C_DOC_NO)
   txtRefDocDate.Text = mCArray(lng_Row, COL.C_REF_DOC_DATE)
   txtDocDate.Text = mCArray(lng_Row, COL.C_DOC_DATE)
   
   '--------------- Tab 3 -------------
   txtRefDocAmt.Text = mCArray(lng_Row, COL.C_REF_DOC_AMT)
   txtTotSendAmt.Text = mCArray(lng_Row, COL.C_TOT_SEND_AMT)
   txtRbWdAmt.Text = mCArray(lng_Row, COL.C_RB_WD_AMT)
   
   If iMode <> edit And iMode <> accept Then
      If mCArray(lng_Row, COL.C_RB_WD_DATE) <> "" Then
         mskDate(0).Text = mCArray(lng_Row, COL.C_RB_WD_DATE)
      Else
         mskDate(0).Text = gConstMskDate
      End If
   End If
   
   If iMode <> accept Then
      cboOfficer.Text = mCArray(lng_Row, COL.C_RECORDER_NAME)
      txtPosition.Text = mCArray(lng_Row, COL.C_RECORDER_POS)
      txtRemark.Text = mCArray(lng_Row, COL.C_REMARK)
   End If
   
   txtCreateUser.Text = mCArray(lng_Row, COL.C_CREATE_USER)
   txtCreateDate.Text = mCArray(lng_Row, COL.C_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(lng_Row, COL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray(lng_Row, COL.C_UPDATE_DATETIME)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim i As Long
   Dim bHaveCheck As Boolean
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
      bHaveCheck = False
      For i = 1 To mCArray.ItemCount
'         If mCArray(i, COL.C_CHECK) = CHK_TRUE Then
         If val(mCArray(i, COL.C_CHECK)) <> 0 Then
            bHaveCheck = True
            Exit For
         End If
      Next i
      
      If Not bHaveCheck Then
         MsgBox GetMsg(Require_Check_InGrid, "รายการค่าเช่ารอถอนคืน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Visible And grdData.Enabled Then
            grdData.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   
      If iMode = accept Then
         If Not AccValidate_Date(mskDate(0).Text, lblDateApprove.Caption, True) Then
            mLock.UnlockUI
            stbMainMenu.Selected(2) = True
            If mskDate(0).Visible And mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      If cboOfficer.Text = "" Then
         MsgBox GetMsg(Missing_Data, lblOfficer.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         stbMainMenu.Selected(2) = True
         If cboOfficer.Visible And cboOfficer.Enabled Then
            cboOfficer.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If txtPosition.Text = "" Then
         MsgBox GetMsg(Missing_Data, lblPosition.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         stbMainMenu.Selected(2) = True
         If txtPosition.Visible And txtPosition.Enabled Then
            txtPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      Call cls.AddCombo(cboOfficer)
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

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = gUser.Default_Budget_Year
   mskDate(1).Text = gConstMskDate
   mskDate(1).Enabled = False
   cmdDate(1).Enabled = False
   mskDate(2).Text = gConstMskDate
   mskDate(2).Enabled = False
   cmdDate(2).Enabled = False
   cboStatus.listindex = 1
   cboOrgRent.listindex = 4
   txtRentCode.Text = ""
   txtOrgRentName.Text = ""
   txtRentCode.Locked = True
   cmdOrgRent.Enabled = False
   
   mskOrg.Text = gConstOrgFormat
   mskOrg.tag = ""
   txtOrgName.Text = ""
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub clearDetail()
On Error GoTo ErrHandle

   ChkAll.value = Unchecked
   
   '-------------- TAB 1 -------------
   txtOrgFullName.Text = ""
   txtRentOrg.Text = ""
   txtRenter.Text = ""
   txtRefDocNo.Text = ""
   txtDocNo.Text = ""
   txtRefDocDate.Text = ""
   txtDocDate.Text = ""
   
   '-------------- TAB 3 -------------
   txtRefDocAmt.Text = ""
   txtTotSendAmt.Text = ""
   txtRbWdAmt.Text = ""
   mskDate(0).Text = gConstMskDate
   cboOfficer.Text = ""
   txtPosition.Text = ""
   txtRemark.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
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
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid_Detail()
On Error GoTo ErrHandle

   If grdDetail.RowCount > 0 Then
      mcArray_Detail.Clear
      mcGridEX_Detail.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearGrid_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid_SendMoney()
On Error GoTo ErrHandle

   If grdSendMoney.RowCount > 0 Then
      mCArray_SendMoney.Clear
      mCGridEX_SendMoney.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid_SendMoney")
   err.Raise gErrhandler.LastErrNo, "ClearGrid_SendMoney", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid_DocRef()
On Error GoTo ErrHandle

   If grdDocRef.RowCount > 0 Then
      mcArray_DocRef.Clear
      mcGridEX_DocRef.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid_DocRef")
   err.Raise gErrhandler.LastErrNo, "ClearGrid_DocRef", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long, m_ColCount_Detail As Long, m_ColCount_SendMoney As Long, m_ColCount_DocRef As Long
Dim m_GXColumns() As GXColumn, m_GXColumns_Detail() As GXColumn, m_GXColumns_SendMoney() As GXColumn, m_GXColumns_DocRef() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mcGridEX_Detail = New CGridEX
Set mCGridEX_SendMoney = New CGridEX
Set mcGridEX_DocRef = New CGridEX

Set mCArray = New CgrdArray
Set mcArray_Detail = New CgrdArray
Set mCArray_SendMoney = New CgrdArray
Set mcArray_DocRef = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call Grid_Init_Default(grdDetail, False, True, True)
   Call Grid_Init_Default(grdSendMoney, False, True, True)
   Call Grid_Init_Default(grdDocRef, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าของปีงบประมาณ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบแจ้งหนี้เลขที่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่งเกิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกยืนยัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึกยืนยัน", 4, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "ค่าเช่ารหัสงาน W", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "ค่าเช่ารหัสงาน V", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "ค่าเช่ารหัสงาน C", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "ค่าเช่ารหัสงาน O", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "ค่าเช่ารหัสงาน S", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "ค่าปรับ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "รวม", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "วันที่ Pay in", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "เลขที่ Pay in", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "GF15", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 6, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_DocRef, m_ColCount_DocRef, jgexText, jgexEditNone, "วันที่", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_DocRef, m_ColCount_DocRef, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_DocRef, m_ColCount_DocRef, jgexText, jgexEditNone, "จำนวนเงิน", 7, jgexAlignRight)
   
   m_TotalWidth = 21
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call CrateGrid(grdDetail, m_GXColumns_Detail, m_TotalWidth, 300)
   Call CrateGrid(grdSendMoney, m_GXColumns_SendMoney, m_TotalWidth, 300)
   Call CrateGrid(grdDocRef, m_GXColumns_DocRef, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
   Call mcArray_Detail.Init(COL_DETAIL.C_COUNT)
   Call mCArray_SendMoney.Init(COL_SEND_MONEY.C_COUNT)
   Call mcArray_DocRef.Init(COL_DOC_REF.C_COUNT)
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mcGridEX_Detail.InitObject(grdDetail, mcArray_Detail, , False)
   Call mCGridEX_SendMoney.InitObject(grdSendMoney, mCArray_SendMoney, , False)
   Call mcGridEX_DocRef.InitObject(grdDocRef, mcArray_DocRef, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = True
   
   mcGridEX_Detail.AutoSortColumn = False
   mcGridEX_Detail.NotColumnResize = True
   
   mCGridEX_SendMoney.AutoSortColumn = False
   mCGridEX_SendMoney.NotColumnResize = True
   
   mcGridEX_DocRef.AutoSortColumn = False
   mcGridEX_DocRef.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cboOrgRent.TabIndex = Index
   Index = Index + 1
   txtRentCode.TabIndex = Index
   Index = Index + 1
   cmdOrgRent.TabIndex = Index
   Index = Index + 1
   txtOrgRentName.TabIndex = Index
   Index = Index + 1
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   cmdShowDetail.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   ChkAll.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   stbMainMenu.TabIndex = Index
   Index = Index + 1
   txtOrgFullName.TabIndex = Index
   Index = Index + 1
   txtRefDocNo.TabIndex = Index
   Index = Index + 1
   txtRefDocDate.TabIndex = Index
   Index = Index + 1
   txtRentOrg.TabIndex = Index
   Index = Index + 1
   txtDocNo.TabIndex = Index
   Index = Index + 1
   txtDocDate.TabIndex = Index
   Index = Index + 1
   txtRenter.TabIndex = Index
   Index = Index + 1
   grdDetail.TabIndex = Index
   Index = Index + 1
   grdSendMoney.TabIndex = Index
   Index = Index + 1
   grdDocRef.TabIndex = Index
   Index = Index + 1
   txtRefDocAmt.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   txtTotSendAmt.TabIndex = Index
   Index = Index + 1
   cboOfficer.TabIndex = Index
   Index = Index + 1
   txtRbWdAmt.TabIndex = Index
   Index = Index + 1
   txtPosition.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
   Index = Index + 1
   cmdApprove.TabIndex = Index
   Index = Index + 1
   cmdCancelAppr.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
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

Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case Initial
         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         cmdCancelAppr.Visible = False
         cmdCancelAppr.Enabled = False
         cmdShowDetail.Visible = True
         cmdShowDetail.Enabled = cBoolTag(cmdShowDetail.tag)
         cmdClear.Visible = True
         cmdClear.Enabled = True
         
         txtYear.Locked = False
'         mskDate(1).Enabled = True
'         cmdDate(1).Enabled = True
'         mskDate(2).Enabled = True
'         cmdDate(2).Enabled = True
         cboStatus.Enabled = True
         cboOrgRent.Enabled = True
         mskOrg.Enabled = True
         cmdOrg.Enabled = True
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
           Select Case cboStatus.listindex
            Case 0
               mskDate(1).Enabled = True
               mskDate(2).Enabled = True
               cmdDate(1).Enabled = True
               cmdDate(2).Enabled = True
            Case 1
               mskDate(1).Text = gConstMskDate
               mskDate(2).Text = gConstMskDate
               mskDate(1).Enabled = False
               mskDate(2).Enabled = False
               cmdDate(1).Enabled = False
               cmdDate(2).Enabled = False
         End Select
            
         If cboOrgRent.listindex <> 4 Then
            txtRentCode.Locked = False
            cmdOrgRent.Enabled = True

         Else
            txtRentCode.Locked = True
            cmdOrgRent.Enabled = False
         End If
         
         ChkAll.Enabled = False
         grdData.Enabled = False
         grdDetail.Enabled = False
         grdSendMoney.Enabled = False
         grdDocRef.Enabled = False
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboOfficer.Enabled = False
         txtPosition.Locked = True
         txtRemark.Locked = True
         ChkAll.value = CHK_FALSE
         grdData.AllowEdit = False
      
      Case edit
         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         cmdShowDetail.Visible = True
         cmdShowDetail.Enabled = False
         cmdClear.Visible = True
         cmdClear.Enabled = False
         
         txtYear.Locked = True
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         mskDate(2).Enabled = False
         cmdDate(2).Enabled = False
         cboStatus.Enabled = False
         cboOrgRent.Enabled = False
         txtRentCode.Locked = True
         cmdOrgRent.Enabled = False
         mskOrg.Enabled = False
         cmdOrg.Enabled = False
         
         ChkAll.Enabled = True
         grdData.Enabled = True
         grdDetail.Enabled = True
         grdSendMoney.Enabled = True
         grdDocRef.Enabled = True
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboOfficer.Enabled = True
         txtPosition.Locked = False
         txtRemark.Locked = False
         grdData.AllowEdit = True
          cmdDetail.Visible = False
         cmdDetail.Enabled = False
      
      Case accept
         cmdApprove.Visible = True
         cmdApprove.Enabled = False
         cmdShowDetail.Visible = True
         cmdShowDetail.Enabled = False
         cmdClear.Visible = True
         cmdClear.Enabled = False
         
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdCancelAppr.Visible = False
         cmdCancelAppr.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         grdData.Enabled = True
         txtYear.Locked = True
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         mskDate(2).Enabled = False
         cmdDate(2).Enabled = False
         cboStatus.Enabled = False
         cboOrgRent.Enabled = False
         txtRentCode.Locked = True
         cmdOrgRent.Enabled = False
         mskOrg.Enabled = False
         cmdOrg.Enabled = False
         
         ChkAll.Enabled = True
         grdData.Enabled = True
         grdDetail.Enabled = True
         grdSendMoney.Enabled = True
         grdDocRef.Enabled = True
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         cboOfficer.Enabled = True
         txtPosition.Locked = False
         txtRemark.Locked = False
         grdData.AllowEdit = True
          cmdDetail.Visible = False
         cmdDetail.Enabled = False
      
      Case Except
         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         cmdShowDetail.Visible = True
         cmdShowDetail.Enabled = False
         cmdClear.Visible = True
         cmdClear.Enabled = False
         
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdCancelAppr.Visible = True
         cmdCancelAppr.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         grdData.Enabled = True
         txtYear.Locked = True
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         mskDate(2).Enabled = False
         cmdDate(2).Enabled = False
         cboStatus.Enabled = False
         cboOrgRent.Enabled = False
         txtRentCode.Locked = False
         cmdOrgRent.Enabled = False
         mskOrg.Enabled = False
         cmdOrg.Enabled = False
         
         ChkAll.Enabled = True
         grdData.Enabled = True
         grdDetail.Enabled = True
         grdSendMoney.Enabled = True
         grdDocRef.Enabled = True
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboOfficer.Enabled = False
         txtPosition.Locked = False
         txtRemark.Locked = False
         grdData.AllowEdit = True
          cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
         
      Case Ready
         Select Case cboStatus.listindex
            Case 0
               cmdApprove.Visible = False
               cmdApprove.Enabled = False
               cmdEdit.Visible = True
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdCancelAppr.Visible = True
               cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
               mskDate(1).Enabled = True
               mskDate(2).Enabled = True
               cmdDate(1).Enabled = True
               cmdDate(2).Enabled = True
                cmdDetail.Visible = False
               cmdDetail.Enabled = False
            Case 1
               cmdApprove.Visible = True
               cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
               cmdEdit.Visible = False
               cmdEdit.Enabled = False
               cmdCancelAppr.Visible = False
               cmdCancelAppr.Enabled = False
               cmdDetail.Visible = False
               cmdDetail.Enabled = False
               
               mskDate(0).Text = gConstMskDate
               mskDate(1).Text = gConstMskDate
               mskDate(2).Text = gConstMskDate
               mskDate(1).Enabled = False
               mskDate(2).Enabled = False
               cmdDate(1).Enabled = False
               cmdDate(2).Enabled = False
               cboOfficer.Text = ""
               txtPosition.Text = ""
               txtRemark.Text = ""
         End Select
         cmdShowDetail.Visible = True
         cmdShowDetail.Enabled = cBoolTag(cmdShowDetail.tag)
         cmdClear.Visible = True
         cmdClear.Enabled = True
         
         txtYear.Locked = False
'         mskDate(1).Enabled = True
'         cmdDate(1).Enabled = True
'         mskDate(2).Enabled = True
'         cmdDate(2).Enabled = True
         cboStatus.Enabled = True
         cboOrgRent.Enabled = True
         txtRentCode.Locked = False
         cmdOrgRent.Enabled = True
         mskOrg.Enabled = True
         cmdOrg.Enabled = True
         
         If cboOrgRent.listindex <> 4 Then
            txtRentCode.Locked = False
            cmdOrgRent.Enabled = True
         Else
            txtRentCode.Locked = True
            cmdOrgRent.Enabled = False
         End If
         
         ChkAll.Enabled = True
         grdData.Enabled = True
         grdDetail.Enabled = True
         grdSendMoney.Enabled = True
         grdDocRef.Enabled = True
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboOfficer.Enabled = False
         txtPosition.Locked = True
         txtRemark.Locked = True
         ChkAll.value = CHK_FALSE
         grdData.AllowEdit = True
        
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   
   stbMainMenu.Left = 120
   Frame(0).Top = 3900
   Frame(0).Left = 120
   Frame(0).Height = 2355
   
   stbMainMenu.TabStop = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Function LookUpAccJournal() As Boolean
On Error GoTo ErrHandle
      
   LookUpAccJournal = False
   
   Dim i As Integer
   Dim strBudgetYear As String
   Dim strOrgID As String
   Dim strJournalDate As String
   Dim strJournalDesc As String
   Dim strEfType As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strTmpEfType As String
   Dim sRevenueTypeID As String
   Dim sMapCode As String
         
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
   For i = 1 To mCArray.ItemCount
      If val(mCArray(i, COL.C_CHECK)) <> 0 Then
         If mCArray(i, COL.C_C_ORG_ID) = mCArray(i, COL.C_RENT_ORG_ID) Then
               strBudgetYear = txtYear.Text
               strOrgID = gUser.ORG_ID
               strJournalDate = DateDMY2YMD(mskDate(0).Text)
               strJournalDesc = "บันทึกยืนยันรายได้รอถอนคืนของ " & mCArray(i, COL.C_RENTER_CODE) & " " & mCArray(i, COL.C_RENTER_FULLNAME) & " อ้างอิงเอกสารเลขที่ " & mCArray(i, COL.C_REF_DOC_NO)
               strEfType = "EF18"
               strJrAmt = Unformat_Money(mCArray(i, COL.C_RB_WD_AMT))
               sRevenueTypeID = mCArray(i, COL.C_REVENUE_TYPE_ID)
               sMapCode = "M158"
            
               Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
            
               strJrFlag = "D"
               Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, "", "", sRevenueTypeID, "")
               strJrFlag = "C"
               Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, "", sMapCode, "", "")
               
               insJournal = True
         End If
      End If
   Next i
   
   If Not mClsJournal.ShowLookUpAccJR And insJournal = True Then
      GoTo BEFORE_EXIT
   End If
   
   LookUpAccJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function LoadData(Optional ByRef retCode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim Index As Long
   Dim pData() As String
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim cls3 As clsPipeData
   Dim tmpArray As CgrdArray
   Dim tmpArray2 As CgrdArray
   Dim tmparray_head As CgrdArray
   Dim tmparray_refdoc As CgrdArray
   Dim sSTATUS As String
   Dim sBUDGET_YEAR As String
   Dim sDATE_FR As String
   Dim sDATE_TO As String
   Dim sORG_ID As String
   Dim sORG_RENT As String
   Dim sRENTER_TYPE As String
   
   Dim lngRecSend As Long
   Dim lngIndexSend As Long
   
   LoadData = False

   mCArray.Clear
   mcArray_Detail.Clear
   mCArray_SendMoney.Clear
   mcArray_DocRef.Clear
   Set tmpArray = New CgrdArray
   Set tmpArray2 = New CgrdArray
   Call tmpArray.Init(COL_DOC_REF.C_COUNT)
   
   Set tmparray_refdoc = New CgrdArray
   Call tmparray_refdoc.Init(COL_DOC_REF.C_COUNT)
   
   Set tmparray_head = New CgrdArray
   Call tmparray_head.Init(COL_SEND_MONEY.C_COUNT)
   
   Set mColle = New Collection
   Set mColle_Head = New Collection
   
   sSTATUS = cboStatus.listindex
   Select Case sSTATUS
      Case 0
         sSTATUS = ACTIVE_CODE
      Case 1
         sSTATUS = CANCEL_CODE
   End Select

   sBUDGET_YEAR = Trim$(txtYear.Text)
   sDATE_FR = DateDMY2YMD(mskDate(1).Text)
   sDATE_TO = DateDMY2YMD(mskDate(2).Text)
   sORG_ID = mskOrg.tag
   sORG_RENT = txtRentCode.tag
   
   Select Case cboOrgRent.listindex
      Case 0
         sRENTER_TYPE = RENTER_TYPE_CODE_A
      Case 1
         sRENTER_TYPE = RENTER_TYPE_CODE_B
      Case 2
         sRENTER_TYPE = RENTER_TYPE_CODE_C
      Case 3
         sRENTER_TYPE = RENTER_TYPE_CODE_D
   End Select

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If sDATE_FR <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RB_DATE_FR", sDATE_FR) Then GoTo BEFORE_EXIT
   End If
   
   If sDATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RB_DATE_TO", sDATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sORG_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If sORG_RENT <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sORG_RENT) Then GoTo BEFORE_EXIT
   End If

   If sRENTER_TYPE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRENTER_TYPE) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A2_LstRBWithdraw", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   retCode = val(gSaSc.SASDGetValue(rcode, "RET_CODE"))
   
   If retCode = RET_DATA_NOT_FOUND Then
      If iMode = Initial Or iMode = Ready Then
         If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
      ElseIf iMode = Add Or iMode = accept Or iMode = Except Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If


   RowCount = val(SASDGetValue(gSaSc, rcode, "INDEX"))
   lngRecSend = 0
   
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode)
   
   lngIndexSend = val(SASDGetValue(gSaSc, rcode, "REC_SEND"))
   Set cls2 = New clsPipeData
   Call cls2.Init(gSaSc, RowPipe, lngIndexSend, COL_SEND_MONEY.C_COUNT, rcode)
   
   For i = 0 To RowCount - 1
   
      ReDim pData(COL.C_COUNT) As String
      
      Call cls.SetValue(i, "RECORD_HEAD")
      pData(COL.C_RB_WD_ID) = cls.GetValue(i)
      pData(COL.C_DOC_TYPE) = cls.GetValue(i)
      pData(COL.C_REF_DOC_ID) = cls.GetValue(i)
      pData(COL.C_REF_DOC_NO) = cls.GetValue(i)
      pData(COL.C_REF_DOC_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.C_REF_DOC_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_DOC_NO) = cls.GetValue(i)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.C_RENTER_ID) = cls.GetValue(i)
      pData(COL.C_RENTER_CODE) = cls.GetValue(i)
      pData(COL.C_RENTER_FULLNAME) = cls.GetValue(i)
      pData(COL.C_REVENUE_TYPE_ID) = cls.GetValue(i)
      pData(COL.C_TOT_SEND_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_RB_WD_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_RB_WD_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.C_RECORDER_NAME) = cls.GetValue(i)
      pData(COL.C_RECORDER_POS) = cls.GetValue(i)
      pData(COL.C_REMARK) = cls.GetValue(i)
      pData(COL.C_CREATE_USER) = cls.GetValue(i)
      pData(COL.C_UPDATE_USER) = cls.GetValue(i)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(i))
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(i))
      pData(COL.C_C_ORG_ID) = cls.GetValue(i)
      pData(COL.C_C_ORG_FULL_NAME) = cls.GetValue(i)
      pData(COL.C_RENT_ORG_ID) = cls.GetValue(i)
      pData(COL.C_RENT_ORG_NAME) = cls.GetValue(i)
      pData(COL.C_W_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_V_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_C_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_O_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_S_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_VAT_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_FINE_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_RENT_BUDGET_YEAR) = cls.GetValue(i)
      
'      pData(COL.C_TOT_AMT) = Format_Money(cls.GetValue(COL.C_TOT_AMT))
      pData(COL.C_CHECK) = CHK_FALSE

      mCArray.Add pData
      
      
      
      Index = val(SASDGetValue_Array(gSaSc, rcode, "INDEX_2", i))
      
      
      Set tmparray_head = New CgrdArray
      Call tmparray_head.Init(COL_SEND_MONEY.C_COUNT)

      For j = 0 To Index - 1
         ReDim pData(0 To COL_SEND_MONEY.C_COUNT) As String
         Call cls2.SetValue(lngRecSend, "RECORD_SEND")
         pData(COL_SEND_MONEY.C_REF_DOC_ID) = cls2.GetValue(lngRecSend)
         pData(COL_SEND_MONEY.C_S_SEND_ID) = cls2.GetValue(lngRecSend)
         pData(COL_SEND_MONEY.C_PAY_IN_NO) = cls2.GetValue(lngRecSend)
         pData(COL_SEND_MONEY.C_GF15_NO) = cls2.GetValue(lngRecSend)
         pData(COL_SEND_MONEY.C_SEND_AMT) = Format_Money(cls2.GetValue(lngRecSend))
         pData(COL_SEND_MONEY.C_PAY_IN_DATE) = ThaiDate(cls2.GetValue(lngRecSend))
   
         tmparray_head.Add pData
   
         rowcount2 = val(SASDGetValue_Array(gSaSc, rcode, row_count, lngRecSend))
         Set cls3 = New clsPipeData
         Call cls3.Init(gSaSc, RowPipe, rowcount2, COL_DOC_REF.C_COUNT, rcode)
         
         Set tmparray_refdoc = New CgrdArray
         Call tmparray_refdoc.Init(COL_DOC_REF.C_COUNT)
         For k = 0 To rowcount2 - 1
            ReDim pData(0 To COL_DOC_REF.C_COUNT) As String
            Call cls3.SetValue(k, "RECORD[" & lngRecSend & "]")
            
            pData(COL_DOC_REF.C_R_SEND_ID) = cls3.GetValue(k)
            pData(COL_DOC_REF.C_RCP_NO) = cls3.GetValue(k)
            pData(COL_DOC_REF.C_RCP_AMT) = Format_Money(cls3.GetValue(k))
            pData(COL_DOC_REF.C_RCP_DATE) = ThaiDate(cls3.GetValue(k))
            
            tmparray_refdoc.Add pData
         Next k
         
         mColle.Add tmparray_refdoc
         lngRecSend = lngRecSend + 1
      Next j
      
      mColle_Head.Add tmparray_head

   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   mcGridEX_Detail.Rebind
   mCGridEX_SendMoney.Rebind
   mcGridEX_DocRef.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sROW_COUNT As Long
   Dim sBUDGET_YEAR As String
   Dim sORG_ID As String
   Dim sRB_WD_DATE As String

   Dim i As Long

   SaveData = False
   
   sBUDGET_YEAR = txtYear.Text
   sRB_WD_DATE = DateDMY2YMD(mskDate(0).Text)
   
   sORG_ID = gUser.ORG_ID

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   sROW_COUNT = 0
   For i = 0 To mCArray.ItemCount - 1
'      If mCArray(i + 1, COL.C_CHECK) = CHK_TRUE Then
      If val(mCArray(i + 1, COL.C_CHECK)) <> 0 Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "RB_WD_ID", mCArray(i + 1, COL.C_RB_WD_ID), sROW_COUNT) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RECORDER_NAME", cboOfficer.Text, sROW_COUNT) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RECORDER_POS", txtPosition.Text, sROW_COUNT) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_NO", mCArray(i + 1, COL.C_REF_DOC_NO), sROW_COUNT) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", txtRemark.Text, sROW_COUNT) Then GoTo BEFORE_EXIT
         
         If iMode = Except Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "RB_WD_DATE", DateDMY2YMD(mCArray(i + 1, COL.C_RB_WD_DATE)), sROW_COUNT) Then GoTo BEFORE_EXIT
         End If
         
         sROW_COUNT = sROW_COUNT + 1
      End If
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", sROW_COUNT) Then GoTo BEFORE_EXIT
   
   If iMode = edit Then
      If Not modUtil.CallService(gSaSc, "A2_UpdRBWithDraw", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
      
   ElseIf iMode = Except Then
       If sROW_COUNT = 0 Then
            Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการยกเลิก อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If grdData.Enabled Then grdData.SetFocus
            grdData.COL = 1
            GoTo BEFORE_EXIT
       End If
   
      If Not modUtil.CallService(gSaSc, "A2_CancelAppRBWithDraw", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
      
   ElseIf iMode = accept Then
      sROW_COUNT = 0
      For i = 0 To mCArray.ItemCount - 1
'         If mCArray(i + 1, COL.C_CHECK) = CHK_TRUE Then
         If val(mCArray(i + 1, COL.C_CHECK)) <> 0 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_BUDGET_YEAR", mCArray(i + 1, COL.C_RENT_BUDGET_YEAR), sROW_COUNT) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "RB_WD_AMT", Unformat_Money(mCArray(i + 1, COL.C_RB_WD_AMT)), sROW_COUNT) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_ORG_ID", mCArray(i + 1, COL.C_RENT_ORG_ID), sROW_COUNT) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "C_ORG_ID", mCArray(i + 1, COL.C_C_ORG_ID), sROW_COUNT) Then GoTo BEFORE_EXIT
            sROW_COUNT = sROW_COUNT + 1
         End If
      Next i
      If Not SASDAddVar(gSaSc, pSASD, "RB_WD_DATE", sRB_WD_DATE) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A2_AppRBWithDraw", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Sub CalculateForMappingData(rowForMap As Long)
On Error GoTo ErrHandle

   Dim i As Long
   Dim tmpArray As CgrdArray
   
   Set tmpArray = New CgrdArray
   
   Call tmpArray.Init(COL_SEND_MONEY.C_COUNT)
      
   For i = 1 To grdData.row
      Call CloneMarray(mColle_Head.Item(i), tmpArray)
      If i <> grdData.row Then
         rowForMap = rowForMap + tmpArray.ItemCount
      Else
         rowForMap = rowForMap + grdSendMoney.row
      End If
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MappingData")
   err.Raise gErrhandler.LastErrNo, "MappingData", gErrhandler.LastErrMsg
End Sub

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

Private Sub cboOrgRent_Change()
On Error GoTo ErrHandle
   
   Call clearDetail
   Call ClearGrid
   Call ClearGrid_Detail
   Call ClearGrid_SendMoney
   Call ClearGrid_DocRef
   
   If txtOrgRentName.Text <> "" Then
      txtRentCode.Text = ""
      txtRentCode.tag = ""
      txtOrgRentName.Text = ""
   End If
   
   If cboOrgRent.listindex = 4 Then
      txtRentCode.Locked = True
      cmdOrgRent.Enabled = False
   Else
      txtRentCode.Locked = False
      cmdOrgRent.Enabled = True
   End If
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOrgRent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOrgRent_Click()
On Error GoTo ErrHandle

   Call clearDetail
   Call ClearGrid
   Call ClearGrid_Detail
   Call ClearGrid_SendMoney
   Call ClearGrid_DocRef
   If txtOrgRentName.Text <> "" Then
      txtRentCode.Text = ""
      txtRentCode.tag = ""
      txtOrgRentName.Text = ""
   End If
   
    If cboOrgRent.listindex = 4 Then
      txtRentCode.Locked = True
      cmdOrgRent.Enabled = False
   Else
      txtRentCode.Locked = False
      cmdOrgRent.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOrgRent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle

   Call clearDetail
   Call ClearGrid
   Call ClearGrid_Detail
   Call ClearGrid_SendMoney
   Call ClearGrid_DocRef
  
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
'   If cboStatus.listindex = 0 Then
'      mskDate(0).Enabled = True
'      mskDate(1).Enabled = True
'      cmdDate(0).Enabled = True
'      cmdDate(1).Enabled = True
'   Else
'      mskDate(0).Enabled = False
'      mskDate(1).Enabled = False
'      cmdDate(0).Enabled = False
'      cmdDate(1).Enabled = False
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call clearDetail
   Call ClearGrid
   Call ClearGrid_Detail
   Call ClearGrid_SendMoney
   Call ClearGrid_DocRef
  
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
'   If cboStatus.listindex = 0 Then
'      mskDate(0).Enabled = True
'      mskDate(1).Enabled = True
'      cmdDate(0).Enabled = True
'      cmdDate(1).Enabled = True
'   Else
'      mskDate(0).Enabled = False
'      mskDate(1).Enabled = False
'      cmdDate(0).Enabled = False
'      cmdDate(1).Enabled = False
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkAll_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   
   Dim i As Long
   
   If ChkAll.value = CHK_FALSE Then
      For i = 1 To mCArray.ItemCount
         mCArray(i, COL.C_CHECK) = CHK_FALSE
      Next i
   Else
      For i = 1 To mCArray.ItemCount
         mCArray(i, COL.C_CHECK) = CHK_TRUE
      Next i
   End If
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle

   Dim i As Long
   iMode = accept
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, COL.C_CHECK) = CHK_FALSE
   Next i
   
   mCGridEX.Rebind
   
   stbMainMenu.Selected(2) = True
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   If mskDate(0).Visible And mskDate(0).Enabled Then
      mskDate(0).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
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

   Call clearDetail
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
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

Private Sub cmdCancelAppr_Click()
On Error GoTo ErrHandle

   Dim retCode As Long

   iMode = Except

   If MsgBox("ต้องการยกเลิกยืนยันรายได้ค่าเช่ารอถอนคืนหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   insJournal = False

   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
         MsgBox "ยกเลิกยืนยันรายได้ค่าเช่ารอถอนคืนเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
         iMode = Initial
         mLock.UnlockUI
         Call clearDetail
         If txtYear.Visible And txtYear.Enabled Then
            txtYear.SetFocus
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
      iMode = Ready
   End If
      
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call clearDetail
   If mBudgetYear <> "" Then txtYear.Text = mBudgetYear
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
    Set frm2 = New frmJournalTracking
    frm2.P_ORG_ID = gUser.ORG_ID
    frm2.P_ORG_CENTER = gUser.ORG_CENTER
    frm2.P_DOC_TYPE = "A206"
    frm2.P_DOC_ID = mCArray(grdData.row, COL.C_RB_WD_ID)
    frm2.P_SERVICE_OPTION = "A"
    frm2.P_APP_CODE = "A2"
    Load frm2
    Call Openform_Child(frm2, frmMain.hwnd, True)

 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Dim i As Long
   iMode = edit
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, COL.C_CHECK) = CHK_FALSE
   Next i
   
   mCGridEX.Rebind
      
   stbMainMenu.Selected(2) = True
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
      
   If cboOfficer.Visible And cboOfficer.Enabled Then
      cboOfficer.SetFocus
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle

   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set cls = New clsOrg
   If Not OnCmdOrgClick(mskOrg, txtOrgName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskOrg.Visible And mskOrg.Enabled Then
      mskOrg.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgRent_Click()
On Error GoTo ErrHandle

   Call OnCmdRenterClick(txtRentCode, txtOrgRentName, cboOrgRent)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgRent_Click")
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
   
   Dim lng_FirstChkRow As Long
   Dim i As Long
   Dim retCode As Long
   insJournal = False
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
'      If mCArray(i, COL.C_CHECK) = CHK_TRUE Then
      If val(mCArray(i, COL.C_CHECK)) <> 0 Then
         lng_FirstChkRow = i
         Exit For
      End If
   Next i

'   If iMode = accept Then
'      If Not LookUpAccJournal Then
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
         MsgBox "บันทึกข้อมูลเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
         iMode = Initial
         mLock.UnlockUI
         Call clearDetail
         If txtYear.Visible And txtYear.Enabled Then
            txtYear.SetFocus
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
      If iMode = edit Then
         grdData.row = i
      End If
      iMode = Ready
   End If
      
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)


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

Private Sub cmdShowDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim eERR As Enum_ErrorType

   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(1), mskDate(2), "วันที่ยืนยัน", "วันที่ยืนยัน (ถึง)", False, False, False, eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      Else
         If mskDate(2).Visible And mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
      
   If cboStatus.listindex < 0 Then
      MsgBox GetMsg(Missing_Data, lblStatus.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboStatus.Visible And cboStatus.Enabled Then
         cboStatus.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Renter_Ex(cboOrgRent, txtRentCode, txtOrgRentName, "ผู้เช่า") Then
      mLock.UnlockUI
      If txtRentCode.Visible And txtRentCode.Enabled Then
         txtRentCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
  If Not AccValidate_Org_Ex(mskOrg, txtOrgName, "ผู้ออกใบแจ้งหนี้", False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If LoadData Then
      iMode = Ready
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   Else
      iMode = Initial
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
   End If
   
   stbMainMenu.Selected(0) = True
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'========================================== Event ==========================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX = New CGridEX
   Set mcGridEX_Detail = New CGridEX
   Set mCGridEX_SendMoney = New CGridEX
   Set mcGridEX_DocRef = New CGridEX
    
   Set mCArray = New CgrdArray
   Set mcArray_Detail = New CgrdArray
   Set mCArray_SendMoney = New CgrdArray
   Set mcArray_DocRef = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdApprove.tag = "APPROVE"
   cmdEdit.tag = "EDIT"
   cmdCancelAppr.tag = "CANCEL"
   cmdShowDetail.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   bFromLoad = True
   
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
   Call SetTabIndex
   
   cboOfficer.Clone = gCboOfficer
   cboOfficer.LockLevel = cbsOffice
   
   cboStatus.Clear
   cboStatus.AddItem "ยืนยันแล้ว"
   cboStatus.AddItem "รอการยืนยัน"
   cboStatus.listindex = 1
   
   cboOrgRent.Clear
   cboOrgRent.AddItem "กรมทางหลวง"
   cboOrgRent.AddItem "หน่วยงานราชการอื่น"
   cboOrgRent.AddItem "เอกชนนิติบุคคล"
   cboOrgRent.AddItem "บุคคลธรรมดา"
   cboOrgRent.AddItem "ทั้งหมด"
   cboOrgRent.listindex = 4
   
   cmdDate.Item(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate.Item(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate.Item(2).Picture = LoadResPicture("CALENDAR", 0)
   iMode = Initial
      
   lblCurrentYear.Caption = lblCurrentYear.Caption & gUser.Default_Budget_Year
   txtYear.Text = gUser.Default_Budget_Year
   
   If bFromS251 Then
      txtYear.Text = mBudgetYear
      mskOrg.Text = ClearMskEd(mskOrg)
      'mskOrg.Text = Format_Org(mOrgCode)
      Call LoadData
      iMode = Ready
   End If
         
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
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

   Call SetTab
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

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mcArray_Detail = Nothing
   Set mcArray_DocRef = Nothing
   Set mCArray_SendMoney = Nothing
   Set mCGridEX = Nothing
   Set mcGridEX_Detail = Nothing
   Set mcGridEX_DocRef = Nothing
   Set mCGridEX_SendMoney = Nothing
   Set frmACCS202 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim BChkAll As Boolean
   Dim lngCount As Long
   
   If iMode <> edit And iMode <> accept Then GoTo BEFORE_EXIT
   If grdData.COL <> COL.C_CHECK + 1 Then GoTo BEFORE_EXIT
   If Not grdData.row > 0 Then GoTo BEFORE_EXIT
   
   Call mCGridEX.RefreshRowIndex(grdData.row)
   
   If val(grdData.value(COL.C_CHECK + 1)) <> 0 Then
      mCArray(grdData.row, COL.C_CHECK) = CHK_TRUE
   Else
      mCArray(grdData.row, COL.C_CHECK) = CHK_FALSE
   End If
   
   BChkAll = True
   lngCount = 0
   For i = 1 To mCArray.ItemCount
      If mCArray(i, COL.C_CHECK) = CHK_FALSE Then
         ChkAll.value = CHK_FALSE
         BChkAll = False
      Else
         lngCount = lngCount + 1
      End If
   Next i
   
   If lngCount = 1 And mCArray(grdData.row, COL.C_CHECK) = CHK_TRUE Then
      lngRow = grdData.row
      bFirstClick = True
   Else
      bFirstClick = False
      lngRow = 0
   End If
   
   If BChkAll Then
      ChkAll.value = CHK_TRUE
   Else
      ChkAll.value = CHK_FALSE
   End If
   
   Call SetFocusGrid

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
   
   Dim lngRow As Long
   
   Call SetFocusGrid
   If mCArray.ItemCount <= 0 Or grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call CloneMarray(mColle_Head.Item(grdData.row), mCArray_SendMoney)
   mCGridEX_SendMoney.Rebind
   
   mcArray_DocRef.Clear
   Call CalculateForMappingData(lngRow)
   
   If mCArray_SendMoney.ItemCount > 0 Then
      Call CloneMarray(mColle.Item(lngRow), mcArray_DocRef)
   End If
   
   mcGridEX_DocRef.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSendMoney_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Dim lngRow As Long
   
   If mCArray_SendMoney.ItemCount <= 0 Or grdSendMoney.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call CalculateForMappingData(lngRow)
   
   Call CloneMarray(mColle.Item(lngRow), mcArray_DocRef)
   mcGridEX_DocRef.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSendMoney_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   If Index = 0 Then
      GoTo BEFORE_EXIT
   End If
   
  If iMode <> Ready Then
       Call clearDetail
       Call ClearGrid
       Call ClearGrid_Detail
       Call ClearGrid_SendMoney
       Call ClearGrid_DocRef
   End If
'   iMode = Initial
'   Call SetMode(Me, iMode)
'   Call SetLocalMode(iMode)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   mskOrg.tag = ""
   txtOrgName.Text = ""
   
'   Set mClsOrg = New clsOrg
   
   Call clearDetail
   Call ClearGrid
   Call ClearGrid_Detail
   Call ClearGrid_SendMoney
   Call ClearGrid_DocRef

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
  If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsOrg
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrg) Then GoTo BEFORE_EXIT
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer

    If Not mLock.LockUI Then
        Exit Sub
    End If

   For iX = 0 To 2
      Frame(iX).Visible = CBool(iX = Index)
      Frame(iX).Left = 120
      Frame(iX).Top = 3900
      Frame(iX).Width = 11415
      Frame(iX).Height = 2355
   Next

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Button ====================================


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   cmdExit.Enabled = False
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

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_Change()
On Error GoTo ErrHandle

   txtRentCode.tag = ""
   txtOrgRentName.Text = ""
   
   Call clearDetail
   Call ClearGrid
   Call ClearGrid_Detail
   Call ClearGrid_SendMoney
   Call ClearGrid_DocRef
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRentCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If GetListIndexByText(cboOrgRent) < 0 Then
      MsgBox GetMsg(Missing_Data, lblOrgRent.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboOrgRent.Visible And cboOrgRent.Enabled Then
         cboOrgRent.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccGetRenter(cboOrgRent, txtRentCode, txtOrgRentName, cls) Then
      GoTo BEFORE_EXIT
   End If
   txtRentCode.tag = cls.gRenterID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call clearDetail
   Call ClearGrid
   Call ClearGrid_Detail
   Call ClearGrid_SendMoney
   Call ClearGrid_DocRef
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
