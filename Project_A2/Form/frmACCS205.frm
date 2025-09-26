VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS205 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8520
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11835
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8520
   ScaleWidth      =   11835
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   79
      Top             =   6645
      Width           =   1335
   End
   Begin VB.Frame FrameTab 
      BackColor       =   &H00E8EFE0&
      Height          =   2000
      Index           =   1
      Left            =   60
      TabIndex        =   39
      Top             =   7000
      Width           =   2000
      Begin GridEX20.GridEX grdData 
         Height          =   1170
         Left            =   120
         TabIndex        =   40
         Top             =   1680
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   2064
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
         FormatStyle(1)  =   "frmACCS205.frx":0000
         FormatStyle(2)  =   "frmACCS205.frx":015C
         FormatStyle(3)  =   "frmACCS205.frx":020C
         FormatStyle(4)  =   "frmACCS205.frx":02C0
         FormatStyle(5)  =   "frmACCS205.frx":0398
         FormatStyle(6)  =   "frmACCS205.frx":0450
         FormatStyle(7)  =   "frmACCS205.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS205.frx":0550
      End
      Begin GridEX20.GridEX grdSendMoney 
         Height          =   1380
         Left            =   120
         TabIndex        =   70
         Top             =   210
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   2434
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
         FormatStyle(1)  =   "frmACCS205.frx":0728
         FormatStyle(2)  =   "frmACCS205.frx":0884
         FormatStyle(3)  =   "frmACCS205.frx":0934
         FormatStyle(4)  =   "frmACCS205.frx":09E8
         FormatStyle(5)  =   "frmACCS205.frx":0AC0
         FormatStyle(6)  =   "frmACCS205.frx":0B78
         FormatStyle(7)  =   "frmACCS205.frx":0C58
         ImageCount      =   0
         PrinterProperties=   "frmACCS205.frx":0C78
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   15
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   14
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   13
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   12
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4125
      TabIndex        =   11
      Top             =   6645
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6620
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2950
         Index           =   0
         Left            =   90
         TabIndex        =   41
         Top             =   3240
         Width           =   11490
         Begin EMS.SmartTextBox txtBalance 
            Height          =   315
            Left            =   9000
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   2175
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtSendMoney 
            Height          =   315
            Left            =   9000
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   1815
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtAmt 
            Height          =   315
            Left            =   9000
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   1455
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   16711680
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtVat 
            Height          =   315
            Left            =   9000
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   1095
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtRent_S 
            Height          =   315
            Left            =   3645
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   2175
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtRent_O 
            Height          =   315
            Left            =   3645
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   1815
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtRent_C 
            Height          =   315
            Left            =   3645
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   1455
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtRent_V 
            Height          =   315
            Left            =   3645
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   1095
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtAmtNoVat 
            Height          =   315
            Left            =   9000
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   735
            Width           =   1740
            _ExtentX        =   3069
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRent_W 
            Height          =   315
            Left            =   3645
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   735
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtPeriod_S 
            Height          =   315
            Left            =   2325
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   2175
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtPeriod_O 
            Height          =   315
            Left            =   2325
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   1815
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtPeriod_C 
            Height          =   315
            Left            =   2325
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   1455
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtPeriod_V 
            Height          =   315
            Left            =   2325
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   1095
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtPeriod_W 
            Height          =   315
            Left            =   2325
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   735
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "คงค้างจำนวน"
            Height          =   195
            Left            =   7965
            TabIndex        =   68
            Top             =   2235
            Width           =   930
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "นำส่งแล้วจำนวน"
            Height          =   195
            Left            =   7740
            TabIndex        =   67
            Top             =   1875
            Width           =   1155
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รวมแจ้งหนี้ทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7560
            TabIndex        =   66
            Top             =   1515
            Width           =   1350
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ภาษีมูลค่าเพิ่ม"
            Height          =   195
            Left            =   7920
            TabIndex        =   65
            Top             =   1155
            Width           =   975
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รวมจำนวนเงินไม่รวมภาษีมูลค่าเพิ่ม"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   6165
            TabIndex        =   64
            Top             =   795
            Width           =   2730
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวนเงินค่าเช่า"
            Height          =   195
            Left            =   3915
            TabIndex        =   63
            Top             =   465
            Width           =   1200
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รองานทุกกรณี (S)"
            Height          =   195
            Left            =   975
            TabIndex        =   62
            Top             =   2235
            Width           =   1230
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "งานนอกกรมฯ (O)"
            Height          =   195
            Left            =   975
            TabIndex        =   61
            Top             =   1875
            Width           =   1230
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "งานฉุกเฉิน/สาธารณะ (C)"
            Height          =   195
            Left            =   450
            TabIndex        =   60
            Top             =   1515
            Width           =   1755
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "งานอื่นๆ ของกรมฯ (V)"
            Height          =   195
            Left            =   675
            TabIndex        =   59
            Top             =   1155
            Width           =   1530
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "งวดที่"
            Height          =   195
            Left            =   2475
            TabIndex        =   58
            Top             =   465
            Width           =   375
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "งานตามหน้าที่ปกติ (W) "
            Height          =   195
            Left            =   630
            TabIndex        =   57
            Top             =   795
            Width           =   1590
         End
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   375
         Left            =   90
         TabIndex        =   69
         Top             =   2880
         Width           =   11475
         _ExtentX        =   20241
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   2
         Top             =   6100
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   3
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
            Left            =   6360
            TabIndex        =   4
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
            TabIndex        =   5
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
            TabIndex        =   6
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   10
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   9
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   8
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   7
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Height          =   2685
         Left            =   90
         TabIndex        =   1
         Top             =   120
         Width           =   11520
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   7755
            TabIndex        =   83
            TabStop         =   0   'False
            Top             =   165
            Width           =   3615
            _ExtentX        =   6376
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
         Begin VB.CommandButton cmdRentOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   7365
            TabIndex        =   81
            Top             =   165
            Width           =   375
         End
         Begin VB.CommandButton cmdDoc 
            Caption         =   "..."
            Height          =   320
            Left            =   3780
            TabIndex        =   76
            Top             =   540
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   4950
            Style           =   1  'Graphical
            TabIndex        =   75
            TabStop         =   0   'False
            Top             =   165
            Width           =   375
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Left            =   2025
            TabIndex        =   73
            Top             =   1620
            Width           =   3315
            _ExtentX        =   5847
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
         Begin EMS.ComboSelect cboOfficer 
            Height          =   315
            Left            =   2025
            TabIndex        =   71
            Top             =   1275
            Width           =   3315
            _ExtentX        =   5847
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   3135
            Style           =   1  'Graphical
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   900
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocClose 
            Height          =   315
            Left            =   2025
            TabIndex        =   36
            Top             =   540
            Width           =   1725
            _ExtentX        =   3043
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
         Begin EMS.SmartTextBox txtReason 
            Height          =   585
            Left            =   2025
            TabIndex        =   31
            Top             =   1995
            Width           =   9345
            _ExtentX        =   16484
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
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
         Begin EMS.SmartTextBox txtBookDate 
            Height          =   315
            Left            =   10275
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1635
            Width           =   1095
            _ExtentX        =   1931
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
         Begin EMS.SmartTextBox txtBookNo 
            Height          =   315
            Left            =   7485
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1635
            Width           =   1725
            _ExtentX        =   3043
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
         Begin EMS.SmartTextBox txtEndDate 
            Height          =   315
            Left            =   10275
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   1275
            Width           =   1095
            _ExtentX        =   1931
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
         Begin EMS.SmartTextBox txtInvoiceDate 
            Height          =   315
            Left            =   7485
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   1275
            Width           =   1095
            _ExtentX        =   1931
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
         Begin EMS.SmartTextBox txtRenter 
            Height          =   315
            Left            =   7485
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   900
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
         Begin VB.CommandButton cmdInvoice 
            Caption         =   "..."
            Height          =   320
            Left            =   9240
            TabIndex        =   18
            Top             =   540
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   7485
            TabIndex        =   17
            Top             =   540
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   556
            Alignment       =   2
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
            Index           =   0
            Left            =   2025
            TabIndex        =   38
            Top             =   900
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   3825
            TabIndex        =   74
            Top             =   165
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2025
            TabIndex        =   78
            Top             =   165
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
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
         Begin MSMask.MaskEdBox mskRentOrg 
            Height          =   300
            Left            =   6660
            TabIndex        =   82
            Top             =   165
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   210
            TabIndex        =   77
            Top             =   225
            Width           =   1740
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   810
            TabIndex        =   72
            Top             =   1680
            Width           =   1140
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1215
            TabIndex        =   35
            Top             =   1335
            Width           =   735
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสืออ้างอิงการปิด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   270
            TabIndex        =   34
            Top             =   960
            Width           =   1680
         End
         Begin VB.Label lblDocClose 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสืออ้างอิงการปิด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   33
            Top             =   600
            Width           =   1725
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3000
            TabIndex        =   32
            Top             =   225
            Width           =   750
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เหตุผลในการปิดใบแจ้งหนี้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   75
            TabIndex        =   25
            Top             =   1995
            Width           =   1875
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสือ"
            Height          =   195
            Left            =   9405
            TabIndex        =   24
            Top             =   1680
            Width           =   795
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือ"
            Height          =   195
            Left            =   6570
            TabIndex        =   23
            Top             =   1680
            Width           =   840
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ครบกำหนดชำระ"
            Height          =   195
            Left            =   8760
            TabIndex        =   22
            Top             =   1335
            Width           =   1470
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่แจ้งหนี้"
            Height          =   195
            Left            =   6585
            TabIndex        =   21
            Top             =   1335
            Width           =   825
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า "
            Height          =   195
            Left            =   7005
            TabIndex        =   20
            Top             =   953
            Width           =   405
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5535
            TabIndex        =   19
            Top             =   225
            Width           =   1035
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบแจ้งหนี้ / เพิ่มหนี้เลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   5655
            TabIndex        =   16
            Top             =   600
            Width           =   1755
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   80
      Top             =   6645
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS205"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS205"
Private Const SCREEN_ID = "ACCS205"
Private Const TITLE_NAME = "การบันทึกปิดใบแจ้งหนี้ (กรณียังชำระไม่ครบ)"

Private Const MENU_NAME_0 = "รายละเอียดการแจ้งหนี้ค่าเช่า"
Private Const MENU_NAME_1 = "รายละเอียดการนำส่งเงิน"

Private Const ORG_CENTER As String = "Y"
Private Const NOT_ORG_CENTER As String = "N"

Private mCGridEX As CGridEX
Private mCGridEX_SendMoney As CGridEX
Private mCArray As CgrdArray
Private mCArray_SendMoney As CgrdArray
Dim mColle As Collection
Private mClsRentOrg As clsOrg

Private mOrgFullcode As String
Private mOrgId As String

Private iMode As Enum_ScrMode

Private m_INV_ID As String
Private m_DCC_ID As String
Private m_DOC_CLOSE As String
Private sCloseID As String

Private Enum COL_Sendmoney
   C_SEND_TREASURY_NO
   C_PAY_IN_DATE
   C_PAY_IN_NO
   C_DEPOSIT_EXCQ_ID
   C_SENDER_NAME
   C_GF10_NO
   C_GF13_NO
   C_GF16_NO
   C_GF15_NO
   C_SEND_TREASURY_ID
   C_COUNT
End Enum

Private Enum COL
   C_NO
   C_RCP_DATE
   C_RCP_NO
   C_RCP_AMT
   C_COUNT
End Enum

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   
   stbMainMenu.Left = 90
   FrameTab(0).Top = 3240
   FrameTab(0).Left = 90
   
   stbMainMenu.TabStop = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> txtYear.name And obj.name <> txtDocClose.name And obj.name <> txtDocNo.name Then
         obj.Text = ""
      End If
   Next obj

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboOfficer.Text = ""
   m_INV_ID = ""
   m_DCC_ID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub clearDataInvoice()
On Error GoTo ErrHandle

      Call ClearGrid
      txtRenter.Text = ""
      txtInvoiceDate.Text = ""
      txtEndDate.Text = ""
      txtBookNo.Text = ""
      txtBookDate.Text = ""
      txtPeriod_W.Text = ""
      txtPeriod_V.Text = ""
      txtPeriod_C.Text = ""
      txtPeriod_O.Text = ""
      txtPeriod_S.Text = ""
      txtRent_W.Text = ""
      txtRent_V.Text = ""
      txtRent_C.Text = ""
      txtRent_O.Text = ""
      txtRent_S.Text = ""
      txtAmtNoVat.Text = ""
      txtVat.Text = ""
      txtAmt.Text = ""
      txtSendMoney.Text = ""
      txtBalance.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearDataInvoice")
   err.Raise gErrhandler.LastErrNo, "clearDataInvoice", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdSendMoney.RowCount > 0 Then
      mCArray_SendMoney.Clear
      mCGridEX_SendMoney.Rebind
   End If
   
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

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtDocNo.TabIndex = Index
   Index = Index + 1
   cmdInvoice.TabIndex = Index
   Index = Index + 1
   txtDocClose.TabIndex = Index
   Index = Index + 1
   cmdDoc.TabIndex = Index
   Index = Index + 1
'   txtOrg.TabIndex = Index
'   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   txtRenter.TabIndex = Index
   Index = Index + 1
   cboOfficer.TabIndex = Index
   Index = Index + 1
   txtInvoiceDate.TabIndex = Index
   Index = Index + 1
   txtEndDate.TabIndex = Index
   Index = Index + 1
   txtPosition.TabIndex = Index
   Index = Index + 1
   txtBookNo.TabIndex = Index
   Index = Index + 1
   txtBookDate.TabIndex = Index
   Index = Index + 1
   txtReason.TabIndex = Index
   Index = Index + 1
   stbMainMenu.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   txtYear.DisableBackColor = COLOR_ENABLED_TEXT
   txtYear.DisableForeColor = CONST_TEXT_BLACK
   
   txtDocClose.Enabled = True
   txtDocClose.TabStop = True
   txtDocClose.alignment = vbLeftJustify
   txtDocClose.InputStyle = eNormal
   txtDocClose.MaxLength = 40
   txtDocClose.MaxValue = 0
   txtDocClose.DisableBackColor = COLOR_ENABLED_TEXT
   txtDocClose.DisableForeColor = CONST_TEXT_BLACK
   
   cmdDoc.TabStop = True
   
   txtDocNo.Enabled = True
   txtDocNo.TabStop = True
   txtDocNo.alignment = vbLeftJustify
   txtDocNo.InputStyle = eNormal
   txtDocNo.MaxLength = 20
   txtDocNo.MaxValue = 0
   txtDocNo.DisableBackColor = COLOR_ENABLED_TEXT
   txtDocNo.DisableForeColor = CONST_TEXT_BLACK
   
   cmdInvoice.TabStop = True
   
'   txtOrg.Enabled = False
'   txtOrg.TabStop = False
'   txtOrg.alignment = vbLeftJustify
'   txtOrg.DisableBackColor = COLOR_DISABLED_TEXT
'   txtOrg.DisableForeColor = CONST_TEXT_BLACK
   
   mskDate(1).Mask = gConstMskDateFormat
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   cmdDate(1).TabStop = True
   
   mskDate(0).Mask = gConstMskDateFormat
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   cmdDate(0).TabStop = True
   
   txtRenter.Enabled = False
   txtRenter.TabStop = False
   txtRenter.alignment = vbLeftJustify
   txtRenter.DisableBackColor = COLOR_DISABLED_TEXT
   txtRenter.DisableForeColor = CONST_TEXT_BLACK
   
   cboOfficer.Enabled = True
   cboOfficer.TabStop = True
   
   txtInvoiceDate.Enabled = False
   txtInvoiceDate.TabStop = False
   txtInvoiceDate.alignment = vbCenter
   txtInvoiceDate.DisableBackColor = COLOR_DISABLED_TEXT
   txtInvoiceDate.DisableForeColor = CONST_TEXT_BLACK
   
   txtEndDate.Enabled = False
   txtEndDate.TabStop = False
   txtEndDate.alignment = vbCenter
   txtEndDate.DisableBackColor = COLOR_DISABLED_TEXT
   txtEndDate.DisableForeColor = CONST_TEXT_BLACK
   
   txtPosition.Enabled = True
   txtPosition.TabStop = True
   txtPosition.alignment = vbLeftJustify
   txtPosition.InputStyle = eNormal
   txtPosition.MaxLength = 100
   txtPosition.MaxValue = 0
   txtPosition.DisableBackColor = COLOR_ENABLED_TEXT
   txtPosition.DisableForeColor = CONST_TEXT_BLACK
   
   txtBookNo.Enabled = False
   txtBookNo.TabStop = False
   txtBookNo.alignment = vbLeftJustify
   txtBookNo.DisableBackColor = COLOR_DISABLED_TEXT
   txtBookNo.DisableForeColor = CONST_TEXT_BLACK
   
   txtBookDate.Enabled = False
   txtBookDate.TabStop = False
   txtBookDate.alignment = vbCenter
   txtBookDate.DisableBackColor = COLOR_DISABLED_TEXT
   txtBookDate.DisableForeColor = CONST_TEXT_BLACK
   
   txtReason.Enabled = True
   txtReason.TabStop = True
   txtReason.alignment = vbLeftJustify
   txtReason.InputStyle = eNormal
   txtReason.MaxLength = 250
   txtReason.MaxValue = 0
   txtReason.DisableBackColor = COLOR_ENABLED_TEXT
   txtReason.DisableForeColor = CONST_TEXT_BLACK
   
   txtPeriod_W.Enabled = False
   txtPeriod_W.TabStop = False
   txtPeriod_W.alignment = vbCenter
   txtPeriod_W.DisableBackColor = COLOR_DISABLED_TEXT
   txtPeriod_W.DisableForeColor = CONST_TEXT_BLACK
   
   txtPeriod_V.Enabled = False
   txtPeriod_V.TabStop = False
   txtPeriod_V.alignment = vbCenter
   txtPeriod_V.DisableBackColor = COLOR_DISABLED_TEXT
   txtPeriod_V.DisableForeColor = CONST_TEXT_BLACK
   
   txtPeriod_C.Enabled = False
   txtPeriod_C.TabStop = False
   txtPeriod_C.alignment = vbCenter
   txtPeriod_C.DisableBackColor = COLOR_DISABLED_TEXT
   txtPeriod_C.DisableForeColor = CONST_TEXT_BLACK
   
   txtPeriod_O.Enabled = False
   txtPeriod_O.TabStop = False
   txtPeriod_O.alignment = vbCenter
   txtPeriod_O.DisableBackColor = COLOR_DISABLED_TEXT
   txtPeriod_O.DisableForeColor = CONST_TEXT_BLACK
   
   txtPeriod_S.Enabled = False
   txtPeriod_S.TabStop = False
   txtPeriod_S.alignment = vbCenter
   txtPeriod_S.DisableBackColor = COLOR_DISABLED_TEXT
   txtPeriod_S.DisableForeColor = CONST_TEXT_BLACK
   
   txtRent_W.Enabled = False
   txtRent_W.TabStop = False
   txtRent_W.alignment = vbRightJustify
   txtRent_W.DisableBackColor = COLOR_DISABLED_TEXT
   txtRent_W.DisableForeColor = CONST_TEXT_BLACK
   
   txtRent_V.Enabled = False
   txtRent_V.TabStop = False
   txtRent_V.alignment = vbRightJustify
   txtRent_V.DisableBackColor = COLOR_DISABLED_TEXT
   txtRent_V.DisableForeColor = CONST_TEXT_BLACK
   
   txtRent_C.Enabled = False
   txtRent_C.TabStop = False
   txtRent_C.alignment = vbRightJustify
   txtRent_C.DisableBackColor = COLOR_DISABLED_TEXT
   txtRent_C.DisableForeColor = CONST_TEXT_BLACK
   
   txtRent_O.Enabled = False
   txtRent_O.TabStop = False
   txtRent_O.alignment = vbRightJustify
   txtRent_O.DisableBackColor = COLOR_DISABLED_TEXT
   txtRent_O.DisableForeColor = CONST_TEXT_BLACK
   
   txtRent_S.Enabled = False
   txtRent_S.TabStop = False
   txtRent_S.alignment = vbRightJustify
   txtRent_S.DisableBackColor = COLOR_DISABLED_TEXT
   txtRent_S.DisableForeColor = CONST_TEXT_BLACK
   
   txtAmtNoVat.Enabled = False
   txtAmtNoVat.TabStop = False
   txtAmtNoVat.alignment = vbRightJustify
   txtAmtNoVat.DisableBackColor = COLOR_DISABLED_TEXT
   txtAmtNoVat.DisableForeColor = CONST_TEXT_BLACK
   txtAmtNoVat.TextFont.Bold = True
   
   txtVat.Enabled = False
   txtVat.TabStop = False
   txtVat.alignment = vbRightJustify
   txtVat.DisableBackColor = COLOR_DISABLED_TEXT
   txtVat.DisableForeColor = CONST_TEXT_BLACK

   txtAmt.Enabled = False
   txtAmt.TabStop = False
   txtAmt.alignment = vbRightJustify
   txtAmt.DisableBackColor = COLOR_DISABLED_TEXT
   txtAmt.DisableForeColor = CONST_TEXT_BLUE
   txtAmt.TextFont.Bold = True
   
   txtSendMoney.Enabled = False
   txtSendMoney.TabStop = False
   txtSendMoney.alignment = vbRightJustify
   txtSendMoney.DisableBackColor = COLOR_DISABLED_TEXT
   txtSendMoney.DisableForeColor = CONST_TEXT_BLACK

   txtBalance.Enabled = False
   txtBalance.TabStop = False
   txtBalance.alignment = vbRightJustify
   txtBalance.DisableBackColor = COLOR_DISABLED_TEXT
   txtBalance.DisableForeColor = CONST_TEXT_BLACK
   
   cmdAdd.TabStop = True
   cmdEdit.TabStop = True
   cmdDelete.TabStop = True
   cmdSearch.TabStop = True
   cmdSave.TabStop = True
   cmdCancel.TabStop = True
   cmdExit.TabStop = True
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDoc.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   
   cboOfficer.Clone = gCboOfficer
   cboOfficer.LockLevel = cbsOffice
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   txtYear.Text = gUser.Default_Budget_Year

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_ColCount_SendMoney As Long
   Dim m_GXColumns() As GXColumn
   Dim m_GXColumns_SendMoney()  As GXColumn
   Dim m_TotalWidth As Long
   Dim fmtCon As JSFmtCondition

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Set mCGridEX_SendMoney = New CGridEX
   Set mCArray_SendMoney = New CgrdArray

   Call Grid_Init_Default(grdSendMoney, False, True, True)
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "เลขที่เอกสารนำส่งเงิน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "วันที่ใบนำฝาก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "เลขที่ใบนำฝาก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "รหัสเงินฝาก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "ชื่อผู้นำส่ง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "เลขที่ GF10", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "เลขที่ GF13", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "เลขที่ GF16", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_SendMoney, m_ColCount_SendMoney, jgexText, jgexEditNone, "เลขที่ GF15", 3, jgexAlignCenter)
     
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 6, jgexAlignRight)
   
   m_TotalWidth = 18

   Call CrateGrid(grdSendMoney, m_GXColumns_SendMoney, m_TotalWidth, 350)
   Call mCArray_SendMoney.Init(COL_Sendmoney.C_COUNT)
   Call mCGridEX_SendMoney.InitObject(grdSendMoney, mCArray_SendMoney, , False)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX_SendMoney.AutoSortColumn = False
   mCGridEX_SendMoney.NotColumnResize = True

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   Set fmtCon = grdData.FmtConditions.Add(COL.C_RCP_NO + 1, jgexEqual, "รวม")
   fmtCon.FormatStyle.FontBold = True
   fmtCon.FormatStyle.BackColor = &HC0FFFF

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = mode
   
   If iMode = Ready Then
      If gUser.ORG_ID = mOrgId Then
         Call SetMode(Me, iMode)
      Else
         Call SetMode(Me, Initial)
      End If
   Else
      Call SetMode(Me, iMode)
   End If
   
   
   
   Select Case mode
      Case Initial, Ready
         txtYear.Enabled = True
         txtYear.TabStop = True
         txtDocClose.Enabled = False
         txtDocClose.TabStop = False
         cmdDoc.Enabled = cBoolTag(cmdDoc.tag)
         txtDocNo.Enabled = False
         txtDocNo.TabStop = False
         cmdInvoice.Enabled = False
         
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboOfficer.Enabled = False
         txtPosition.Enabled = False
         txtPosition.TabStop = False
         txtReason.Enabled = False
         txtReason.TabStop = False
         
         mskRentOrg.Enabled = False
         cmdRentOrg.Enabled = False

         
      Case Add
         txtYear.Enabled = True
         txtYear.TabStop = True
         txtDocClose.Enabled = True
         txtDocClose.TabStop = True
         cmdDoc.Enabled = False
         txtDocNo.Enabled = True
         txtDocNo.TabStop = True
         cmdInvoice.Enabled = True
         
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         cboOfficer.Enabled = True
         txtPosition.Enabled = True
         txtPosition.TabStop = True
         txtReason.Enabled = True
         txtReason.TabStop = True
         
         mskRentOrg.Text = Format_Org(gUser.org_fullcode)
         txtRentOrgName.Text = gUser.org_name
         
         If gUser.IsOrgCenter Then
            mskRentOrg.Enabled = True
            cmdRentOrg.Enabled = True
         Else
            mskRentOrg.Enabled = False
            cmdRentOrg.Enabled = False
         End If
      
      Case edit
         txtYear.Enabled = False
         txtYear.TabStop = False
         txtDocClose.Enabled = True
         txtDocClose.TabStop = True
         cmdDoc.Enabled = False
         txtDocNo.Enabled = False
         txtDocNo.TabStop = False
         cmdInvoice.Enabled = False
         
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         cboOfficer.Enabled = True
         txtPosition.Enabled = True
         txtPosition.TabStop = True
         txtReason.Enabled = True
         txtReason.TabStop = True
         mskRentOrg.Enabled = False
         cmdRentOrg.Enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date(mskDate(1).Text, "วันที่บันทึก", True, True) Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
    If Not AccValidate_Org_Ex(mskRentOrg, txtRentOrgName, "ศูนย์ฯ ผู้ให้เช่า") Then
      mLock.UnlockUI
      If mskRentOrg.Visible And mskRentOrg.Enabled Then
         mskRentOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(1).Text, txtInvoiceDate.Text, "วันที่บันทึก", "วันที่แจ้งหนี้", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDocNo.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "ใบแจ้งหนี้ / เพิ่มหนี้เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If m_INV_ID = "" And m_DCC_ID = "" Then
      If iMode = Add Then
         MsgBox GetMsg(Missing_Data, "ใบแจ้งหนี้ / เพิ่มหนี้เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf iMode = edit Then
         MsgBox GetMsg(Missing_Data, "เลขที่หนังสืออ้างอิงการปิด"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtDocClose.Visible And txtDocClose.Enabled Then
            txtDocClose.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Trim$(txtDocClose.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "เลขที่หนังสืออ้างอิงการปิด"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtDocClose.Visible And txtDocClose.Enabled Then
         txtDocClose.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(0).Text, "วันที่หนังสืออ้างอิงการปิด", True) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Not AccValidate_Date_Compare(mskDate(0).Text, txtInvoiceDate.Text, "วันที่หนังสืออ้างอิงการปิด", "วันที่แจ้งหนี้", DATECMP_LESSER) Then
'      mLock.UnlockUI
'      If mskDate(0).Visible And mskDate(0).Enabled Then
'         mskDate(0).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
      
    If Trim$(cboOfficer.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "ชื่อผู้บันทึก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboOfficer.Visible And cboOfficer.Enabled Then
         cboOfficer.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPosition.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้บันทึก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPosition.Visible And txtPosition.Enabled Then
         txtPosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReason.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "เหตุผลในการปิดใบแจ้งหนี้"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtReason.Visible And txtReason.Enabled Then
         txtReason.SetFocus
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

Private Function GetCloseInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim recCount As Long
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim tmpArray As CgrdArray
   Dim tmpArray2 As CgrdArray
   Dim j As Long
   
   Dim sCLOSE_DOC_NO As String
   Dim sBUDGET_YEAR As String
   Dim sORG_CENTER As String
   Dim dbl_Amt As Double

   GetCloseInvoice = False

   mCArray.Clear
   mCArray_SendMoney.Clear
   Set tmpArray = New CgrdArray
   Set tmpArray2 = New CgrdArray
   Call tmpArray.Init(COL.C_COUNT)
   Set mColle = New Collection
   
   sCLOSE_DOC_NO = txtDocClose.Text
   sBUDGET_YEAR = txtYear.Text
   
   If gUser.IsOrgCenter Then
      sORG_CENTER = ORG_CENTER
   Else
      sORG_CENTER = NOT_ORG_CENTER
   End If


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_INV_ID", sCloseID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sORG_CENTER) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A2_GetCloseInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   m_INV_ID = SASDGetValue(gSaSc, rcode, "INV_ID")
   m_DCC_ID = SASDGetValue(gSaSc, rcode, "DCC_ID")

   txtDocClose.tag = SASDGetValue(gSaSc, rcode, "CLOSE_INV_ID")
   mskDate(0).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CLOSE_DOC_DATE"))
   mskDate(1).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CLOSE_DATE"))
   cboOfficer.Text = SASDGetValue(gSaSc, rcode, "RECORDER_NAME")
   txtPosition.Text = SASDGetValue(gSaSc, rcode, "RECORDER_POS")
   txtReason.Text = SASDGetValue(gSaSc, rcode, "REASON_CLOSE")
   mOrgId = SASDGetValue(gSaSc, rcode, "ORG_ID")
   mOrgFullcode = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   mskRentOrg.Text = Format_Org(mOrgFullcode)
   txtRentOrgName.Text = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   txtDocNo.Text = SASDGetValue(gSaSc, rcode, "INV_DOC_NO")
   txtRenter.Text = SASDGetValue(gSaSc, rcode, "RENTER_NAME")
   txtInvoiceDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "INV_DOC_DATE"))
   txtEndDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DUE_DATE"))
   txtBookNo.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   txtBookDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   
   txtPeriod_W.Text = SASDGetValue(gSaSc, rcode, "W_SEQ_NO")
   txtPeriod_V.Text = SASDGetValue(gSaSc, rcode, "V_SEQ_NO")
   txtPeriod_C.Text = SASDGetValue(gSaSc, rcode, "C_SEQ_NO")
   txtPeriod_O.Text = SASDGetValue(gSaSc, rcode, "O_SEQ_NO")
   txtPeriod_S.Text = SASDGetValue(gSaSc, rcode, "S_SEQ_NO")
   
   txtRent_W.Text = Format_Money(SASDGetValue(gSaSc, rcode, "W_AMT"))
   txtRent_V.Text = Format_Money(SASDGetValue(gSaSc, rcode, "V_AMT"))
   txtRent_C.Text = Format_Money(SASDGetValue(gSaSc, rcode, "C_AMT"))
   txtRent_O.Text = Format_Money(SASDGetValue(gSaSc, rcode, "O_AMT"))
   txtRent_S.Text = Format_Money(SASDGetValue(gSaSc, rcode, "S_AMT"))
   
   txtAmtNoVat.Text = Format_Money(SASDGetValue(gSaSc, rcode, "TOTAL_AMT_NO_VAT"))
   txtVat.Text = Format_Money(SASDGetValue(gSaSc, rcode, "VAT_AMT"))
   txtAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "TOTAL_AMT"))
   txtSendMoney.Text = Format_Money(SASDGetValue(gSaSc, rcode, "SEND_AMT"))
   txtBalance.Text = Format_Money(str(CDbl(Unformat_Money(txtAmt.Text)) - CDbl(Unformat_Money(txtSendMoney.Text))))
   
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   Set cls = New clsPipeData
   recCount = val(SASDGetValue(gSaSc, rcode, "REC_COUNT"))
   Call cls.Init(gSaSc, RowPipe, recCount, COL_Sendmoney.C_COUNT, rcode)
   For i = 0 To recCount - 1
      ReDim pData(COL_Sendmoney.C_COUNT) As String
      Call cls.SetValue(i, "RECORD")
   
      pData(COL_Sendmoney.C_SEND_TREASURY_ID) = cls.GetValue(i)
      pData(COL_Sendmoney.C_SEND_TREASURY_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_PAY_IN_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_PAY_IN_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL_Sendmoney.C_DEPOSIT_EXCQ_ID) = cls.GetValue(i)
      pData(COL_Sendmoney.C_SENDER_NAME) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF10_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF13_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF16_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF15_NO) = cls.GetValue(i)
      mCArray_SendMoney.Add pData

      RowCount = val(SASDGetValue_Array(gSaSc, rcode, row_count, i))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode)
      
      dbl_Amt = 0
      Set tmpArray = New CgrdArray
      Call tmpArray.Init(COL.C_COUNT)
      For j = 0 To RowCount - 1
         ReDim pData(COL.C_COUNT) As String
         ReDim pData(0 To COL.C_COUNT) As String
         Call cls2.SetValue(j, "RECORD[" & i & "]")
    
         pData(COL.C_NO) = j + 1
         pData(COL.C_RCP_NO) = cls2.GetValue(j)
         pData(COL.C_RCP_DATE) = ThaiDate(cls2.GetValue(j))
         pData(COL.C_RCP_AMT) = Format_Money(cls2.GetValue(j))
         
         dbl_Amt = dbl_Amt + CDbl(Unformat_Money(pData(COL.C_RCP_AMT)))
         tmpArray.Add pData
      Next j
      
      pData(COL.C_NO) = ""
      pData(COL.C_RCP_DATE) = ""
      pData(COL.C_RCP_NO) = "รวม"
      pData(COL.C_RCP_AMT) = Format_Money(str(dbl_Amt))
      tmpArray.Add pData
      
      Call CloneCGridArray(tmpArray, tmpArray2)
      mColle.Add tmpArray2
      
   Next i
   m_DOC_CLOSE = txtDocClose.Text
   GetCloseInvoice = True

BEFORE_EXIT:
   mCGridEX_SendMoney.Rebind
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCloseInvoice")
   err.Raise gErrhandler.LastErrNo, "GetCloseInvoice", gErrhandler.LastErrMsg
End Function

Private Function GetInvoiceDn() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim recCount As Long
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim tmpArray As CgrdArray
   Dim tmpArray2 As CgrdArray
   Dim j As Long
   
   Dim sDOC_NO As String
   Dim sBUDGET_YEAR As String
   Dim sORG_CENTER As String
   Dim sORG_ID As String
   Dim dbl_Amt As Double

   GetInvoiceDn = False

   mCArray.Clear
   mCArray_SendMoney.Clear
   Set tmpArray = New CgrdArray
   Set tmpArray2 = New CgrdArray
   Call tmpArray.Init(COL.C_COUNT)
   Set mColle = New Collection
   
   sDOC_NO = txtDocNo.Text
   sBUDGET_YEAR = txtYear.Text
   sORG_CENTER = gUser.ORG_CENTER
      
   If Not AccValidate_Org_Ex(mskRentOrg, txtRentOrgName, "ศูนย์ฯ ผู้ให้เช่า") Then
      mLock.UnlockUI
      If mskRentOrg.Visible And mskRentOrg.Enabled Then
         mskRentOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   sORG_ID = mskRentOrg.tag

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A2_GetInvoiceDn", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   m_INV_ID = SASDGetValue(gSaSc, rcode, "INV_ID")
   m_DCC_ID = SASDGetValue(gSaSc, rcode, "DCC_ID")

   mskRentOrg.Text = Format_Org(SASDGetValue(gSaSc, rcode, "ORG_FULLCODE"))
   txtRentOrgName.Text = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   txtRenter.Text = SASDGetValue(gSaSc, rcode, "RENTER_NAME")
   txtInvoiceDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "INV_DOC_DATE"))
   txtEndDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DUE_DATE"))
   txtBookNo.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   txtBookDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))

   txtPeriod_W.Text = SASDGetValue(gSaSc, rcode, "W_SEQ_NO")
   txtPeriod_V.Text = SASDGetValue(gSaSc, rcode, "V_SEQ_NO")
   txtPeriod_C.Text = SASDGetValue(gSaSc, rcode, "C_SEQ_NO")
   txtPeriod_O.Text = SASDGetValue(gSaSc, rcode, "O_SEQ_NO")
   txtPeriod_S.Text = SASDGetValue(gSaSc, rcode, "S_SEQ_NO")
   
   txtRent_W.Text = Format_Money(SASDGetValue(gSaSc, rcode, "W_AMT"))
   txtRent_V.Text = Format_Money(SASDGetValue(gSaSc, rcode, "V_AMT"))
   txtRent_C.Text = Format_Money(SASDGetValue(gSaSc, rcode, "C_AMT"))
   txtRent_O.Text = Format_Money(SASDGetValue(gSaSc, rcode, "O_AMT"))
   txtRent_S.Text = Format_Money(SASDGetValue(gSaSc, rcode, "S_AMT"))
   
   txtAmtNoVat.Text = Format_Money(SASDGetValue(gSaSc, rcode, "TOTAL_AMT_NO_VAT"))
   txtVat.Text = Format_Money(SASDGetValue(gSaSc, rcode, "VAT_AMT"))
   txtAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "TOTAL_AMT"))
   txtSendMoney.Text = Format_Money(SASDGetValue(gSaSc, rcode, "SEND_AMT"))
   txtBalance.Text = Format_Money(str(CDbl(Unformat_Money(txtAmt.Text)) - CDbl(Unformat_Money(txtSendMoney.Text))))
   
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   Set cls = New clsPipeData
   recCount = val(SASDGetValue(gSaSc, rcode, "REC_COUNT"))
   Call cls.Init(gSaSc, RowPipe, recCount, COL_Sendmoney.C_COUNT, rcode)
   For i = 0 To recCount - 1
      ReDim pData(COL_Sendmoney.C_COUNT) As String
      Call cls.SetValue(i, "RECORD")
   
      pData(COL_Sendmoney.C_SEND_TREASURY_ID) = cls.GetValue(i)
      pData(COL_Sendmoney.C_SEND_TREASURY_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_PAY_IN_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_PAY_IN_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL_Sendmoney.C_DEPOSIT_EXCQ_ID) = cls.GetValue(i)
      pData(COL_Sendmoney.C_SENDER_NAME) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF10_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF13_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF16_NO) = cls.GetValue(i)
      pData(COL_Sendmoney.C_GF15_NO) = cls.GetValue(i)
      mCArray_SendMoney.Add pData

      RowCount = val(SASDGetValue_Array(gSaSc, rcode, row_count, i))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode)
      
      Set tmpArray = New CgrdArray
      Call tmpArray.Init(COL.C_COUNT)
      For j = 0 To RowCount - 1
         ReDim pData(COL.C_COUNT) As String
         ReDim pData(0 To COL.C_COUNT) As String
         Call cls2.SetValue(j, "RECORD[" & i & "]")
    
         pData(COL.C_NO) = j + 1
         pData(COL.C_RCP_NO) = cls2.GetValue(j)
         pData(COL.C_RCP_DATE) = ThaiDate(cls2.GetValue(j))
         pData(COL.C_RCP_AMT) = Format_Money(cls2.GetValue(j))
         
         dbl_Amt = dbl_Amt + CDbl(Unformat_Money(pData(COL.C_RCP_AMT)))
         tmpArray.Add pData
      Next j
      
      pData(COL.C_NO) = ""
      pData(COL.C_RCP_DATE) = ""
      pData(COL.C_RCP_NO) = "รวม"
      pData(COL.C_RCP_AMT) = Format_Money(str(dbl_Amt))
      tmpArray.Add pData
      
      Call CloneCGridArray(tmpArray, tmpArray2)
      mColle.Add tmpArray2
      
   Next i

   GetInvoiceDn = True

BEFORE_EXIT:
   mCGridEX_SendMoney.Rebind
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetInvoiceDn")
   err.Raise gErrhandler.LastErrNo, "GetInvoiceDn", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   
   Dim sBUDGET_YEAR As String
   Dim sCLOSE_DATE As String
   Dim sCLOSE_DOC_NO As String
   Dim sCLOSE_DOC_DATE As String
   Dim sCLOSE_INV_AMT As String
   Dim sRECORDER_NAME As String
   Dim sRECORDER_POS As String
   Dim sREASON_CLOSE As String

   InsertData = False
   
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sCLOSE_DATE = DateDMY2YMD(mskDate(1).Text)
   sCLOSE_DOC_NO = Trim$(txtDocClose.Text)
   sCLOSE_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
   sCLOSE_INV_AMT = Unformat_Money(txtBalance.Text)
   sRECORDER_NAME = Trim$(cboOfficer.Text)
   sRECORDER_POS = Trim$(txtPosition.Text)
   sREASON_CLOSE = Trim$(txtReason.Text)
         
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DATE", sCLOSE_DATE) Then GoTo BEFORE_EXIT
   
   If m_INV_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "INV_ID", m_INV_ID) Then GoTo BEFORE_EXIT
   End If
   
   If m_DCC_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", m_DCC_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DOC_NO", sCLOSE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DOC_DATE", sCLOSE_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_INV_AMT", sCLOSE_INV_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", sRECORDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", sRECORDER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REASON_CLOSE", sREASON_CLOSE) Then GoTo BEFORE_EXIT
                     
   If Not modUtil.CallService(gSaSc, "A2_InsCloseInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   sCloseID = SASDGetValue(gSaSc, rcode, "CLOSE_INV_ID")
   txtDocClose.tag = sCloseID
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   
   Dim sBUDGET_YEAR As String
   Dim sCLOSE_DATE As String
   Dim sCLOSE_DOC_NO As String
   Dim sCLOSE_DOC_DATE As String
   Dim sCLOSE_INV_ID As String
   Dim sRECORDER_NAME As String
   Dim sRECORDER_POS As String
   Dim sREASON_CLOSE As String

   UpdateData = False
   
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sCLOSE_DATE = DateDMY2YMD(mskDate(1).Text)
   sCLOSE_DOC_NO = Trim$(txtDocClose.Text)
   sCLOSE_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
   sCLOSE_INV_ID = txtDocClose.tag
   sRECORDER_NAME = Trim$(cboOfficer.Text)
   sRECORDER_POS = Trim$(txtPosition.Text)
   sREASON_CLOSE = Trim$(txtReason.Text)
         
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DATE", sCLOSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DOC_NO", sCLOSE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DOC_DATE", sCLOSE_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_INV_ID", sCLOSE_INV_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", sRECORDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", sRECORDER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REASON_CLOSE", sREASON_CLOSE) Then GoTo BEFORE_EXIT
   
   If m_INV_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "INV_ID", m_INV_ID) Then GoTo BEFORE_EXIT
   End If
   
   If m_DCC_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", m_DCC_ID) Then GoTo BEFORE_EXIT
   End If
                     
   If Not modUtil.CallService(gSaSc, "A2_UpdCloseInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
         
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sBUDGET_YEAR As String
   Dim sCLOSE_DATE As String
   Dim sCLOSE_DOC_NO As String
   Dim sCLOSE_DOC_DATE As String
   Dim sCLOSE_INV_ID As String

   DeleteData = False
   
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sCLOSE_DATE = DateDMY2YMD(mskDate(1).Text)
   sCLOSE_DOC_NO = Trim$(txtDocClose.Text)
   sCLOSE_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
   sCLOSE_INV_ID = txtDocClose.tag
         
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DATE", sCLOSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DOC_NO", sCLOSE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DOC_DATE", sCLOSE_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_INV_ID", sCLOSE_INV_ID) Then GoTo BEFORE_EXIT
   
   If m_INV_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "INV_ID", m_INV_ID) Then GoTo BEFORE_EXIT
   End If
   
   If m_DCC_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", m_DCC_ID) Then GoTo BEFORE_EXIT
   End If
                     
   If Not modUtil.CallService(gSaSc, "A2_DelCloseInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
         
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearData
   Call ClearGrid
   txtDocClose.Text = ""
   txtDocNo.Text = ""
   Call SetLocalMode(Add)

   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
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

   If iMode = Add Then
      Call ClearData
      Call ClearGrid
      txtDocNo.Text = ""
      txtDocClose.Text = ""
      txtYear.Text = gUser.Default_Budget_Year
      Call SetLocalMode(Initial)
   ElseIf iMode = edit Then
      If txtDocClose.Text <> m_DOC_CLOSE Then
         txtDocClose.Text = m_DOC_CLOSE
      End If
      If Not GetCloseInvoice Then
         GoTo BEFORE_EXIT
      End If
      Call SetLocalMode(Ready)
   End If
   
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, " บันทึกปิดใบแจ้งหนี้ (กรณียังชำระไม่ครบ) "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   Call ClearGrid
   txtYear.Text = ""
   txtDocNo.Text = ""
   txtDocClose.Text = ""
   
   Call SetLocalMode(Initial)
   mLock.UnlockUI
   If cmdSearch.Visible And cmdSearch.Enabled Then
      cmdSearch.SetFocus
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

Private Sub cmdDoc_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS205s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS205s
   frm.P_IN_BUDGET_YEAR = txtYear.Text
   
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      txtYear.Text = frm.P_BUDGET_YEAR
      txtDocClose.Text = frm.P_DOC_NO
      m_DOC_CLOSE = frm.P_DOC_NO
      sCloseID = frm.P_CLOSE_ID
      If Not GetCloseInvoice Then
         Call ClearData
         Call ClearGrid
         txtYear.Text = ""
         txtDocClose.Text = ""
         txtDocNo.Text = ""
         Call SetLocalMode(Initial)
         GoTo BEFORE_EXIT
      Else
         Call SetLocalMode(Ready)
      End If
   End If

   Unload frm
   
   mLock.UnlockUI
   If txtDocClose.Visible And txtDocClose.Enabled Then
      txtDocClose.SetFocus
   End If
   
   stbMainMenu.Selected(0) = True

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Call SetLocalMode(edit)
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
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

Private Sub cmdRentOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskRentOrg, txtRentOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentOrg_Click")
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

   If iMode = Add Then
      If Not InsertData Then
         GoTo BEFORE_EXIT
      End If
   ElseIf iMode = edit Then
      If Not UpdateData Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetCloseInvoice Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(Ready)
   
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

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call initGrid
   Call SetProperty
   Call SetTabindex
   Call InitData
   
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   mskRentOrg.Text = gConstOrgFormat
   txtRentOrgName.Text = ""
   Call SetLocalMode(Initial)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If cmdSearch.Visible And cmdSearch.Enabled Then
      cmdSearch.SetFocus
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
   
   Call SetTab
   Call Refresh_Tab_Control(Me)
   stbMainMenu.ZOrder (1)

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

Private Sub grdSendMoney_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If mCArray_SendMoney.ItemCount <= 0 Or grdSendMoney.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call CloneMarray(mColle.Item(grdSendMoney.Row), mCArray)
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSendMoney_RowColChange")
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

Private Sub mskRentOrg_Change()
On Error GoTo ErrHandle
   
   txtRentOrgName.Text = ""
   mskRentOrg.tag = ""
   Call clearDataInvoice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrg_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskRentOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsRentOrg = New clsOrg
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsRentOrg, mskRentOrg)
   txtRentOrgName.Text = mClsRentOrg.org_name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrg_KeyPress")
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

   For iX = 0 To 1
      FrameTab(iX).Visible = CBool(iX = Index)
      FrameTab(iX).Left = 90
      FrameTab(iX).Top = 3240
      FrameTab(iX).Width = 11490
      FrameTab(iX).Height = 2950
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

'=================================== Button ===================================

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

Private Sub cmdInvoice_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS225
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS225
   frm.P_STEP_FLAG = "A"
   frm.P_IN_BUDGET_YEAR = txtYear.Text
   Load frm
   frm.Show vbModal
   If Not frm.P_SELECT_CANCEL Then
      Call clearDataInvoice
      txtDocNo.Text = frm.P_DOC_NO
      txtYear.Text = frm.P_BUDGET_YEAR
      mskRentOrg.Text = Format_Org(frm.P_ORG_CODE)
      txtRentOrgName.Text = frm.P_ORG_NAME
      If Not GetInvoiceDn Then
         GoTo BEFORE_EXIT
      End If
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
   End If
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInvoice_NO_Click")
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

   Dim frm As frmACCS205s

   Set frm = New frmACCS205s
   frm.P_IN_BUDGET_YEAR = txtYear.Text
   
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      txtYear.Text = frm.P_BUDGET_YEAR
      txtDocClose.Text = frm.P_DOC_NO
      m_DOC_CLOSE = frm.P_DOC_NO
      sCloseID = frm.P_CLOSE_ID
      If Not GetCloseInvoice Then
         Call ClearData
         Call ClearGrid
         txtYear.Text = ""
         txtDocClose.Text = ""
         txtDocNo.Text = ""
         Call SetLocalMode(Initial)
         GoTo BEFORE_EXIT
      Else
         Call SetLocalMode(Ready)
      End If
   End If

   Unload frm
   mLock.UnlockUI
   If txtDocClose.Visible And txtDocClose.Enabled Then
      txtDocClose.SetFocus
   End If
   stbMainMenu.Selected(0) = True

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInvoice_NO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub txtDocClose_Change()
On Error GoTo ErrHandle
   
   If iMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   Call ClearGrid
   txtDocNo.Text = ""
   
   Call SetLocalMode(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocClose_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocClose_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocClose)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocClose_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocClose_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If iMode = Add Or iMode = edit Then
      GoTo BEFORE_EXIT
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   If txtDocClose.Text = "" Then
      MsgBox GetMsg(Missing_Data, lblDocClose.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtDocClose.Visible And txtDocClose.Enabled Then
         txtDocClose.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not GetCloseInvoice Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(Ready)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocClose_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call clearDataInvoice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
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

   If iMode <> Add Then GoTo BEFORE_EXIT
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If txtDocNo.Text = "" Then GoTo BEFORE_EXIT
      
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskRentOrg, txtRentOrgName, "ศูนย์ฯ ผู้ให้เช่า") Then
      mLock.UnlockUI
      If mskRentOrg.Visible And mskRentOrg.Enabled Then
         mskRentOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not GetInvoiceDn Then
      Call clearDataInvoice
      GoTo BEFORE_EXIT
   End If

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

Private Sub txtReason_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtReason)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReason_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call ClearData
   txtDocClose.Text = ""
   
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
