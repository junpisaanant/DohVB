VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS708 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7650
   ClientLeft      =   1020
   ClientTop       =   1590
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7650
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยืนยันการปรับยอด"
      Height          =   300
      Index           =   0
      Left            =   4680
      TabIndex        =   17
      Top             =   6720
      Width           =   1700
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   16
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   4
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   1
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9315
      TabIndex        =   3
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   2
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   6
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraAdjust 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Height          =   4695
         Left            =   120
         TabIndex        =   18
         Top             =   1440
         Width           =   11415
         Begin VB.CommandButton cmdAddItem 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10005
            TabIndex        =   69
            Top             =   1800
            Width           =   1200
         End
         Begin VB.CommandButton cmdDeleteItem 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9990
            TabIndex        =   68
            Top             =   2520
            Width           =   1200
         End
         Begin VB.CommandButton cmdEditItem 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9990
            TabIndex        =   67
            Top             =   2160
            Width           =   1200
         End
         Begin VB.CommandButton cmdPart 
            Caption         =   "..."
            Height          =   300
            Left            =   2715
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   2160
            Width           =   315
         End
         Begin VB.Frame fraAdjustDetail 
            BackColor       =   &H00E8EFE0&
            Height          =   855
            Left            =   780
            TabIndex        =   20
            Top             =   3270
            Width           =   9825
            Begin VB.OptionButton optAdjustType 
               BackColor       =   &H00E8EFE0&
               Caption         =   "จ่าย"
               Height          =   255
               Index           =   1
               Left            =   900
               TabIndex        =   22
               Top             =   520
               Width           =   735
            End
            Begin VB.OptionButton optAdjustType 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รับ"
               Height          =   255
               Index           =   0
               Left            =   900
               TabIndex        =   21
               Top             =   170
               Width           =   735
            End
            Begin EMS.SmartTextBox txtUnitPrice 
               Height          =   315
               Left            =   4980
               TabIndex        =   23
               Top             =   300
               Width           =   1800
               _ExtentX        =   3175
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   0
               MaxLength       =   12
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
               Left            =   2340
               TabIndex        =   24
               Top             =   300
               Width           =   1245
               _ExtentX        =   2196
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   7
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
            Begin EMS.SmartTextBox txtTotalPrice 
               Height          =   315
               Left            =   7785
               TabIndex        =   25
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
               InputStyle      =   3
               MaxValue        =   0
               MaxLength       =   24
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
            Begin VB.Label lblTotalPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคารวม"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7110
               TabIndex        =   29
               Top             =   300
               Width           =   630
            End
            Begin VB.Label lblAdjustType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ปรับยอด"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   75
               TabIndex        =   28
               Top             =   300
               Width           =   600
            End
            Begin VB.Label lblQuantity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1800
               TabIndex        =   27
               Top             =   300
               Width           =   495
            End
            Begin VB.Label lblUnitPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อหน่วย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   3975
               TabIndex        =   26
               Top             =   300
               Width           =   960
            End
         End
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   300
            Left            =   2025
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1800
            Width           =   315
         End
         Begin EMS.SmartTextBox txtPartSize 
            Height          =   315
            Left            =   1260
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   2520
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   3075
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   2160
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1260
            TabIndex        =   33
            Top             =   4215
            Width           =   8115
            _ExtentX        =   14314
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
         Begin EMS.SmartTextBox txtPartTypeName 
            Height          =   315
            Left            =   2040
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2880
            Width           =   3600
            _ExtentX        =   6350
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   7680
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   1800
            Width           =   975
            _ExtentX        =   1720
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
         Begin EMS.SmartTextBox txtPartModel 
            Height          =   315
            Left            =   3240
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   2520
            Width           =   2400
            _ExtentX        =   4233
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
         Begin EMS.SmartTextBox txtTotalStock 
            Height          =   315
            Left            =   7680
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxValue        =   99999999
            MaxLength       =   8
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
            Left            =   1260
            TabIndex        =   38
            Top             =   1800
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   2370
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   1800
            Width           =   3285
            _ExtentX        =   5794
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
         Begin EMS.SmartTextBox txtPartTypeCode 
            Height          =   315
            Left            =   1260
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   2880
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
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1260
            TabIndex        =   41
            Top             =   2160
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtAfterAdjustStock 
            Height          =   315
            Left            =   7680
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   2520
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxValue        =   99999999
            MaxLength       =   8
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
            Height          =   1575
            Left            =   120
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   120
            Width           =   11115
            _ExtentX        =   19606
            _ExtentY        =   2778
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS708.frx":0000
            Column(2)       =   "frmEMSS708.frx":00C8
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS708.frx":016C
            FormatStyle(2)  =   "frmEMSS708.frx":02C8
            FormatStyle(3)  =   "frmEMSS708.frx":0378
            FormatStyle(4)  =   "frmEMSS708.frx":042C
            FormatStyle(5)  =   "frmEMSS708.frx":0504
            FormatStyle(6)  =   "frmEMSS708.frx":05BC
            ImageCount      =   0
            PrinterProperties=   "frmEMSS708.frx":069C
         End
         Begin VB.CommandButton cmdCancelItem 
            Caption         =   "ยกเลิกรายการ"
            Height          =   315
            Left            =   9990
            TabIndex        =   70
            Top             =   2160
            Width           =   1200
         End
         Begin VB.CommandButton cmdSaveItem 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   10005
            TabIndex        =   71
            Top             =   1800
            Width           =   1200
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   480
            TabIndex        =   51
            Top             =   4215
            Width           =   675
         End
         Begin VB.Label lblPartSize 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ขนาดพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   50
            Top             =   2520
            Width           =   705
         End
         Begin VB.Label lblPart 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   195
            TabIndex        =   49
            Top             =   2160
            Width           =   960
         End
         Begin VB.Label lblPartType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   285
            TabIndex        =   48
            Top             =   2880
            Width           =   870
         End
         Begin VB.Label lblUnit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6960
            TabIndex        =   47
            Top             =   1800
            Width           =   645
         End
         Begin VB.Label lblPartModel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รุ่น"
            Height          =   195
            Left            =   2925
            TabIndex        =   46
            Top             =   2520
            Width           =   210
         End
         Begin VB.Label lblTotalStock 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดคงเหลือ"
            Height          =   195
            Left            =   6765
            TabIndex        =   45
            Top             =   2160
            Width           =   840
         End
         Begin VB.Label lblMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   570
            TabIndex        =   44
            Top             =   1815
            Width           =   585
         End
         Begin VB.Label lblAfterAdjustStock 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดคงเหลือหลังปรับยอด"
            Height          =   195
            Left            =   5895
            TabIndex        =   43
            Top             =   2520
            Width           =   1710
         End
      End
      Begin VB.Frame fraBottom 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   30
         TabIndex        =   7
         Top             =   6240
         Width           =   11385
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDateTime 
            Height          =   315
            Left            =   3420
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
            Left            =   6300
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateDateTime 
            Height          =   315
            Left            =   9390
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   0
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   180
            TabIndex        =   15
            Top             =   45
            Width           =   555
         End
         Begin VB.Label lblCreateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2760
            TabIndex        =   14
            Top             =   45
            Width           =   855
         End
         Begin VB.Label lblUpdateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   8400
            TabIndex        =   13
            Top             =   45
            Width           =   915
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5580
            TabIndex        =   12
            Top             =   45
            Width           =   735
         End
      End
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1095
         Left            =   120
         TabIndex        =   52
         Top             =   240
         Width           =   11415
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3990
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   7740
            Style           =   1  'Graphical
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7740
            Style           =   1  'Graphical
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   615
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   6720
            TabIndex        =   56
            Top             =   240
            Width           =   990
            _ExtentX        =   1746
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1920
            TabIndex        =   57
            Top             =   240
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   6720
            TabIndex        =   58
            Top             =   615
            Width           =   990
            _ExtentX        =   1746
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1920
            TabIndex        =   59
            Top             =   600
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtBudgetPeriod 
            Height          =   315
            Left            =   3450
            TabIndex        =   60
            Top             =   600
            Width           =   525
            _ExtentX        =   926
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ -"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   9240
            TabIndex        =   72
            Top             =   840
            Width           =   555
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1005
            TabIndex        =   65
            Top             =   630
            Width           =   870
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   990
            TabIndex        =   64
            Top             =   240
            Width           =   885
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5820
            TabIndex        =   63
            Top             =   240
            Width           =   840
         End
         Begin VB.Label lblAdjustDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับยอด"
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
            Left            =   5730
            TabIndex        =   62
            Top             =   660
            Width           =   915
         End
         Begin VB.Label lblBudgetPeriod 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งวด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3090
            TabIndex        =   61
            Top             =   630
            Width           =   270
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   5
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยกเลิกการปรับยอด"
      Height          =   300
      Index           =   1
      Left            =   4680
      TabIndex        =   73
      Top             =   6720
      Width           =   1700
   End
End
Attribute VB_Name = "frmEMSS708"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS708"
Private Const FORM_TITLE = "การปรับยอดคงเหลือ"
Private Const SCREEN_ID = "EMSS708"

Private Const CONST_COL_COUNT = 23
Private Const CONST_MAKE_CODE = 0
Private Const CONST_MAKE_NAME = 1
Private Const CONST_PART_TYPE_NAME = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_UNIT_SHORT_NAME = 5
Private Const CONST_ADJUST_TYPE_DESC = 6
Private Const CONST_QUANTITY = 7
Private Const CONST_TOT_STOCK = 8
Private Const CONST_AFTER_ADJUST_STOCK = 9
Private Const CONST_PART_ADJUST_ID = 10
Private Const CONST_ADJUST_ORDER = 11
Private Const CONST_PART_ID = 12
Private Const CONST_MAKE_ID = 13
Private Const CONST_PART_TYPE_ID = 14
Private Const CONST_PART_TYPE_CODE = 15
Private Const CONST_UNIT_ID = 16
Private Const CONST_UNIT_CODE = 17
Private Const CONST_PART_SIZE = 18
Private Const CONST_PART_MODEL = 19
Private Const CONST_PRICE = 20
Private Const CONST_REMARK = 21
Private Const CONST_ADJUST_TYPE = 22

Private Const CONST_DOC_DATE = 0
Private Const CONST_ADJUST_DATE = 1

Private Const CONST_OPT_ADJUST_TYPE_RECEIVE = 0
Private Const CONST_OPT_ADJUST_TYPE_PAY = 1
Private Const CONST_ADJUST_TYPE_RECEIVE = "R"
Private Const CONST_ADJUST_TYPE_PAY = "P"
Private Const CONST_ADJUST_TYPE_RECEIVE_DESC = "รับ"
Private Const CONST_ADJUST_TYPE_PAY_DESC = "จ่าย"

Private Const CONST_ADJUST_DOC_STATUS_O = "O"
Private Const CONST_ADJUST_DOC_STATUS_C = "C"
Private Const CONST_ADJUST_DOC_STATUS_DESC_O = "จัดทำเอกสาร"
Private Const CONST_ADJUST_DOC_STATUS_DESC_C = "ปรับยอดแล้ว"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode

Private mMakeID As String
Private mPartID As String
Private mFlagProcessByUser As Boolean
Private mFlagMakeCodeOK As Boolean
Private mFlagPartCodeOK As Boolean
Private mPartAdjustID As String
Private mStatus As String
Private mDocNo As String
Private mFlagEditForApprove As Boolean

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
   Set frmEMSS708 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "เอกสารการปรับยอดคงเหลือ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteAdjust Then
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

Private Sub cmdUpdateStatus_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mStatus
      Case CONST_ADJUST_DOC_STATUS_O
         mFlagEditForApprove = True
   
         mMainMode = Edit
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
         If mskDate(CONST_ADJUST_DATE).Enabled Then
            mskDate(CONST_ADJUST_DATE).SetFocus
         End If
         
      Case CONST_ADJUST_DOC_STATUS_C
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการปรับยอด "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CancelAdjust Then
            GoTo BEFORE_EXIT
         End If
         
        If Not GetAdjust Then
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
         If Not InsertAdjust Then
            GoTo BEFORE_EXIT
         End If
         
      Case Edit
         If Not mFlagEditForApprove Then
            If Not UpdateAdjust Then
               GoTo BEFORE_EXIT
            End If
         Else
            If Not ApproveAdjust Then
               GoTo BEFORE_EXIT
            End If
            
            mFlagEditForApprove = False
         End If
   End Select
   
   If Not GetAdjust Then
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
         
         If Not GetAdjust Then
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
   
   Dim CurRow As Integer
   
   If Not ValidateSubData(False) Then
      GoTo BEFORE_EXIT
   End If
   
   CurRow = grdData.row
   
   mCArray(grdData.row, CONST_MAKE_CODE) = txtMakeCode.Text
   mCArray(grdData.row, CONST_MAKE_NAME) = txtMakeName.Text
   mCArray(grdData.row, CONST_MAKE_ID) = mMakeID
   mCArray(grdData.row, CONST_PART_CODE) = txtPartCode.Text
   mCArray(grdData.row, CONST_PART_NAME) = txtPartName.Text
   mCArray(grdData.row, CONST_PART_ID) = mPartID
   mCArray(grdData.row, CONST_PART_SIZE) = txtPartSize.Text
   mCArray(grdData.row, CONST_PART_MODEL) = txtPartModel.Text
   mCArray(grdData.row, CONST_PART_TYPE_CODE) = txtPartTypeCode.Text
   mCArray(grdData.row, CONST_PART_TYPE_NAME) = txtPartTypeName.Text
   mCArray(grdData.row, CONST_UNIT_SHORT_NAME) = txtUnitName.Text
   mCArray(grdData.row, CONST_TOT_STOCK) = txtTotalStock.Text
   mCArray(grdData.row, CONST_AFTER_ADJUST_STOCK) = txtAfterAdjustStock.Text
   
   If optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).value = True Then
      mCArray(grdData.row, CONST_ADJUST_TYPE) = CONST_ADJUST_TYPE_RECEIVE
      mCArray(grdData.row, CONST_ADJUST_TYPE_DESC) = DecodeAdjustType(CONST_ADJUST_TYPE_RECEIVE)
   ElseIf optAdjustType(CONST_OPT_ADJUST_TYPE_PAY).value = True Then
      mCArray(grdData.row, CONST_ADJUST_TYPE) = CONST_ADJUST_TYPE_PAY
      mCArray(grdData.row, CONST_ADJUST_TYPE_DESC) = DecodeAdjustType(CONST_ADJUST_TYPE_PAY)
   End If
   
   mCArray(grdData.row, CONST_QUANTITY) = txtQuantity.Text
   mCArray(grdData.row, CONST_PRICE) = txtUnitPrice.Text
   mCArray(grdData.row, CONST_REMARK) = Trim$(txtRemark.Text)

   mCGridEx.RefreshRowIndex (grdData.row)
   
'   grdData.row = CurRow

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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายละเอียดการปรับยอด "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (grdData.row)
   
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
   
   Dim pData(CONST_COL_COUNT) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   pData(CONST_MAKE_CODE) = txtMakeCode.Text
   pData(CONST_MAKE_NAME) = txtMakeName.Text
   pData(CONST_MAKE_ID) = mMakeID
   pData(CONST_PART_CODE) = txtPartCode.Text
   pData(CONST_PART_NAME) = txtPartName.Text
   pData(CONST_PART_ID) = mPartID
   pData(CONST_PART_SIZE) = txtPartSize.Text
   pData(CONST_PART_MODEL) = txtPartModel.Text
   pData(CONST_PART_TYPE_CODE) = txtPartTypeCode.Text
   pData(CONST_PART_TYPE_NAME) = txtPartTypeName.Text
   pData(CONST_UNIT_SHORT_NAME) = txtUnitName.Text
   pData(CONST_TOT_STOCK) = txtTotalStock.Text
   pData(CONST_AFTER_ADJUST_STOCK) = txtAfterAdjustStock.Text
   
   If optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).value = True Then
      pData(CONST_ADJUST_TYPE) = CONST_ADJUST_TYPE_RECEIVE
      pData(CONST_ADJUST_TYPE_DESC) = DecodeAdjustType(CONST_ADJUST_TYPE_RECEIVE)
   ElseIf optAdjustType(CONST_OPT_ADJUST_TYPE_PAY).value = True Then
      pData(CONST_ADJUST_TYPE) = CONST_ADJUST_TYPE_PAY
      pData(CONST_ADJUST_TYPE_DESC) = DecodeAdjustType(CONST_ADJUST_TYPE_PAY)
   End If
   
   pData(CONST_QUANTITY) = txtQuantity.Text
   pData(CONST_PRICE) = txtUnitPrice.Text
   pData(CONST_REMARK) = Trim$(txtRemark.Text)
   
   mCArray.Add (pData)
   mCGridEx.Rebind
   
   Call ClearSubData
   Me.Enabled = True
   If txtMakeCode.Enabled Then
      txtMakeCode.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelItem_Click()
On Error GoTo ErrHandle

   Call ClearSubData
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then
      grdData.row = mCArray.ItemCount
   End If
   
   mSubMode = Ready
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelItem_Click")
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
   mMakeID = clsMake.MakeID
   txtMakeCode.Text = clsMake.MakeCode
   txtMakeName.Text = clsMake.MakeName
   
   mFlagMakeCodeOK = True
   
BEFORE_EXIT:
   Set frm = Nothing
   Set clsMake = Nothing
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
   
   frm.show vbModal, Me
   
   If Not frm.Choose Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsInventory = frm.gClsInventory
   mMakeID = clsInventory.MakeID
   txtMakeCode.Text = clsInventory.MakeCode
   txtMakeName.Text = clsInventory.MakeName
   mPartID = clsInventory.PartID
   txtPartCode.Text = clsInventory.PartCode
   txtPartName.Text = clsInventory.PartName
   txtPartSize.Text = clsInventory.PartSize
   txtPartModel.Text = clsInventory.PartModel
   txtPartTypeCode.Text = clsInventory.PartTypeCode
   txtPartTypeName.Text = clsInventory.PartTypeName
   txtUnitName.Text = clsInventory.UnitName
   txtTotalStock.Text = clsInventory.TotStock
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   Set frm = Nothing
   Set clsInventory = Nothing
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      Call ClearSubData
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = mCArray(grdData.row, CONST_MAKE_CODE)
   txtMakeName.Text = mCArray(grdData.row, CONST_MAKE_NAME)
   mMakeID = mCArray(grdData.row, CONST_MAKE_ID)
   txtPartCode.Text = mCArray(grdData.row, CONST_PART_CODE)
   txtPartName.Text = mCArray(grdData.row, CONST_PART_NAME)
   mPartID = mCArray(grdData.row, CONST_PART_ID)
   txtPartSize.Text = mCArray(grdData.row, CONST_PART_SIZE)
   txtPartModel.Text = mCArray(grdData.row, CONST_PART_MODEL)
   txtPartTypeCode.Text = mCArray(grdData.row, CONST_PART_TYPE_CODE)
   txtPartTypeName.Text = mCArray(grdData.row, CONST_PART_TYPE_NAME)
   txtUnitName.Text = mCArray(grdData.row, CONST_UNIT_SHORT_NAME)
   txtTotalStock.Text = mCArray(grdData.row, CONST_TOT_STOCK)
   txtAfterAdjustStock.Text = mCArray(grdData.row, CONST_AFTER_ADJUST_STOCK)
   
   Select Case mCArray(grdData.row, CONST_ADJUST_TYPE)
      Case CONST_ADJUST_TYPE_RECEIVE
         optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).value = True
         lblUnitPrice.ForeColor = CONST_TEXT_BLUE
         If mSubMode = Ready Then
            txtUnitPrice.Enabled = True
         End If
      Case CONST_ADJUST_TYPE_PAY
         optAdjustType(CONST_OPT_ADJUST_TYPE_PAY).value = True
         lblUnitPrice.ForeColor = CONST_TEXT_BLACK
         txtUnitPrice.Enabled = False
   End Select
   
   txtQuantity.Text = mCArray(grdData.row, CONST_QUANTITY)
   txtUnitPrice.Text = mCArray(grdData.row, CONST_PRICE)
   txtRemark.Text = mCArray(grdData.row, CONST_REMARK)
   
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
   
   If index <> CONST_ADJUST_DATE Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_ADJUST_DATE).Text, True, , , False) Then
      txtBudgetYear.Text = ""
      txtBudgetPeriod.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtBudgetYear.Text = GetBudgetYear(mskDate(CONST_ADJUST_DATE).Text)
   txtBudgetPeriod.Text = GetPeriod(mskDate(CONST_ADJUST_DATE).Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optAdjustType_Click(index As Integer)
On Error GoTo ErrHandle
   
   Select Case index
      Case CONST_OPT_ADJUST_TYPE_RECEIVE
         lblUnitPrice.ForeColor = CONST_TEXT_BLUE
         txtUnitPrice.Enabled = True
      Case CONST_OPT_ADJUST_TYPE_PAY
         lblUnitPrice.ForeColor = CONST_TEXT_BLACK
         txtUnitPrice.Enabled = False
         txtUnitPrice.Text = ""
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optAdjustType_Click")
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
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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
      MsgBox GetMsg(Missing_Data, "เอกสารเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
   End If
   
   mDocNo = Trim$(txtDocNo.Text)
   
   If Not GetAdjust Then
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
   
   If Not GetInventory(clsInventory, mMakeID, txtPartCode.Text, , True, mPartID) Then
      GoTo BEFORE_EXIT
   End If
   
   txtPartCode.Text = clsInventory.PartCode
   txtPartName.Text = clsInventory.PartName
   mPartID = clsInventory.PartID
   txtPartTypeCode.Text = clsInventory.PartTypeCode
   txtPartTypeName.Text = clsInventory.PartTypeName
   txtPartSize.Text = clsInventory.PartSize
   txtPartModel.Text = clsInventory.PartModel
   txtUnitName.Text = clsInventory.UnitName
   txtTotalStock.Text = clsInventory.TotStock
   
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

Private Sub txtQuantity_Change()
On Error GoTo ErrHandle

   Call CalculateTotalPrice

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitPrice_Change()
On Error GoTo ErrHandle

   Call CalculateTotalPrice

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitPrice_Change")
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
   mskDate(CONST_DOC_DATE).TabIndex = index
   index = index + 1
   txtBudgetYear.TabIndex = index
   index = index + 1
   txtBudgetPeriod.TabIndex = index
   index = index + 1
   mskDate(CONST_ADJUST_DATE).TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   txtMakeCode.TabIndex = index
   index = index + 1
   cmdMake.TabIndex = index
   index = index + 1
   txtMakeName.TabIndex = index
   index = index + 1
   txtPartCode.TabIndex = index
   index = index + 1
   cmdPart.TabIndex = index
   index = index + 1
   txtPartName.TabIndex = index
   index = index + 1
   txtPartSize.TabIndex = index
   index = index + 1
   txtPartModel.TabIndex = index
   index = index + 1
   txtPartTypeCode.TabIndex = index
   index = index + 1
   txtPartTypeName.TabIndex = index
   index = index + 1
   txtUnitName.TabIndex = index
   index = index + 1
   txtTotalStock.TabIndex = index
   index = index + 1
   txtAfterAdjustStock.TabIndex = index
   index = index + 1
   optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).TabIndex = index
   index = index + 1
   optAdjustType(CONST_OPT_ADJUST_TYPE_PAY).TabIndex = index
   index = index + 1
   txtQuantity.TabIndex = index
   index = index + 1
   txtUnitPrice.TabIndex = index
   index = index + 1
   txtTotalPrice.TabIndex = index
   index = index + 1
   txtRemark.TabIndex = index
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
         obj.maxLength = 0
         obj.MaxValue = 0
      End If
   Next
   
   txtDocNo.maxLength = 20
   txtBudgetYear.MaxValue = 9999
   txtBudgetYear.alignment = vbCenter
   txtBudgetYear.InputStyle = eNumberOnly
   txtBudgetPeriod.MaxValue = 99
   txtBudgetPeriod.alignment = vbCenter
   txtBudgetPeriod.InputStyle = eNumberOnly
   
   txtMakeCode.maxLength = 5
   txtPartCode.maxLength = 20
   
   txtTotalStock.alignment = vbRightJustify
   txtTotalStock.InputStyle = eNumberHasComma
   txtTotalStock.MaxValue = 999999999
   txtAfterAdjustStock.alignment = vbRightJustify
   txtAfterAdjustStock.InputStyle = eNumberHasComma
   txtAfterAdjustStock.MaxValue = 999999999
   
   txtQuantity.alignment = vbRightJustify
   txtQuantity.InputStyle = eNumberHasComma
   txtQuantity.MaxValue = 999999
   txtUnitPrice.alignment = vbRightJustify
   txtUnitPrice.InputStyle = eCurrency
   txtUnitPrice.MaxValue = 100000000000000#
   txtTotalPrice.alignment = vbRightJustify
   txtRemark.maxLength = 250
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปรับยอด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือหลังปรับยอด", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ADJ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADJUST_ORDER", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_SIZE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_MODEL", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PRICE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADJUST_TYPE", 0, jgexAlignCenter, , , False)
   
   

   m_TotalWidth = 26

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   Dim flagEnabled As Boolean
   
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
         cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         
         lblBudgetYear.ForeColor = CONST_TEXT_BLACK
         lblBudgetPeriod.ForeColor = CONST_TEXT_BLACK
         lblAdjustDate.ForeColor = CONST_TEXT_BLACK
      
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
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         
         lblBudgetYear.ForeColor = CONST_TEXT_BLACK
         lblBudgetPeriod.ForeColor = CONST_TEXT_BLACK
         lblAdjustDate.ForeColor = CONST_TEXT_BLACK
         
         Select Case mStatus
            Case CONST_ADJUST_DOC_STATUS_O
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
               
               cmdUpdateStatus(0).Visible = True
               cmdUpdateStatus(1).Visible = False
               cmdUpdateStatus(0).Enabled = cBoolTag(cmdUpdateStatus(0).tag)
               
            Case CONST_ADJUST_DOC_STATUS_C
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
               cmdUpdateStatus(0).Visible = False
               cmdUpdateStatus(1).Visible = True
               cmdUpdateStatus(1).Enabled = cBoolTag(cmdUpdateStatus(1).tag)
               
            Case Else
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
               cmdUpdateStatus(0).Visible = True
               cmdUpdateStatus(1).Visible = False
               cmdUpdateStatus(0).Enabled = False
               
         End Select
         
      Case Add       'Add
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         
         lblBudgetYear.ForeColor = CONST_TEXT_BLACK
         lblBudgetPeriod.ForeColor = CONST_TEXT_BLACK
         lblAdjustDate.ForeColor = CONST_TEXT_BLACK
         
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
         mskDate(CONST_DOC_DATE).Enabled = True
         cmdDate(CONST_DOC_DATE).Enabled = True
           
      Case Edit         'Edit
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
         If Not mFlagEditForApprove Then
            lblDocNo.ForeColor = CONST_TEXT_RED
            lblDocDate.ForeColor = CONST_TEXT_BLUE
            
            lblBudgetYear.ForeColor = CONST_TEXT_BLACK
            lblBudgetPeriod.ForeColor = CONST_TEXT_BLACK
            lblAdjustDate.ForeColor = CONST_TEXT_BLACK
            
            txtDocNo.Enabled = True
            cmdDocNo.Enabled = False
            mskDate(CONST_DOC_DATE).Enabled = True
            cmdDate(CONST_DOC_DATE).Enabled = True
         Else
            lblDocNo.ForeColor = CONST_TEXT_BLACK
            lblDocDate.ForeColor = CONST_TEXT_BLACK
            
            lblBudgetYear.ForeColor = CONST_TEXT_BLUE
            lblBudgetPeriod.ForeColor = CONST_TEXT_BLUE
            lblAdjustDate.ForeColor = CONST_TEXT_BLUE
            
            txtDocNo.Enabled = False
            cmdDocNo.Enabled = False
            txtBudgetYear.Enabled = True
            txtBudgetPeriod.Enabled = True
            mskDate(CONST_ADJUST_DATE).Enabled = True
            cmdDate(CONST_ADJUST_DATE).Enabled = True
         End If
         
   End Select
   
   'SubMode
   Select Case mSubMode
      Case Initial      'Initial
         grdData.Enabled = True
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         txtMakeCode.Enabled = False
         cmdMake.Enabled = False
         txtPartCode.Enabled = False
         cmdPart.Enabled = False
         
         optAdjustType(0).Enabled = False
         optAdjustType(1).Enabled = False
         txtQuantity.Enabled = False
         txtUnitPrice.Enabled = False
         txtRemark.Enabled = False
         
      Case Ready  'Ready
         grdData.Enabled = True
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = True
         cmdDeleteItem.Visible = True
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         If mCArray.ItemCount > 0 Then
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = True
            cmdDeleteItem.Enabled = True
            
            flagEnabled = True
         Else
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Enabled = False
            
            flagEnabled = False
         End If
         
         txtMakeCode.Enabled = flagEnabled
         cmdMake.Enabled = flagEnabled
         txtPartCode.Enabled = flagEnabled
         cmdPart.Enabled = flagEnabled
         
         optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).Enabled = flagEnabled
         optAdjustType(CONST_OPT_ADJUST_TYPE_PAY).Enabled = flagEnabled
         txtQuantity.Enabled = flagEnabled
         If optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).value Then
            txtUnitPrice.Enabled = flagEnabled
         ElseIf optAdjustType(CONST_OPT_ADJUST_TYPE_PAY).value Then
            txtUnitPrice.Enabled = False
         Else
            txtUnitPrice.Enabled = flagEnabled
         End If
         
         txtRemark.Enabled = flagEnabled
      
      Case Add       'Add
         grdData.Enabled = False
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = True
         cmdCancelItem.Visible = True
         
         cmdSaveItem.Enabled = True
         cmdCancelItem.Enabled = True
         
         txtMakeCode.Enabled = True
         cmdMake.Enabled = True
         txtPartCode.Enabled = True
         cmdPart.Enabled = True
         
         optAdjustType(0).Enabled = True
         optAdjustType(1).Enabled = True
         txtQuantity.Enabled = True
         txtUnitPrice.Enabled = True
         txtRemark.Enabled = True
         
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
         If exOption <> obj.name Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is OptionButton Then
         obj.value = False
      End If
   Next
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lblStatus.Caption = "สถานะ -"
   mPartAdjustID = ""
   mStatus = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   Err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData(Optional ByVal exOption As String)
On Error GoTo ErrHandle
   
   Select Case exOption
      Case "txtMakeCode"
         mMakeID = ""
         txtMakeName.Text = ""
         mPartID = ""
         txtPartCode.Text = ""
         txtPartName.Text = ""
         
      Case "txtPartCode"
         mPartID = ""
         txtPartName.Text = ""
         
      Case Else
         mMakeID = ""
         txtMakeCode.Text = ""
         txtMakeName.Text = ""
         mPartID = ""
         txtPartCode.Text = ""
         txtPartName.Text = ""
         
   End Select
   
   txtPartSize.Text = ""
   txtPartModel.Text = ""
   txtPartTypeCode.Text = ""
   txtPartTypeName.Text = ""
   txtUnitName.Text = ""
   txtTotalStock.Text = ""
   txtAfterAdjustStock.Text = ""
   
   optAdjustType(0).value = False
   optAdjustType(1).value = False
   txtQuantity.Text = ""
   txtUnitPrice.Text = ""
   txtTotalPrice.Text = ""
   txtRemark.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function GetAdjust() As Boolean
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
   
   GetAdjust = False
   
   strServiceName = "E7_GetAdjust"
   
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
   mPartAdjustID = SASDGetValue(gSASc, lngSout, "PART_ADJUST_ID")
   mskDate(CONST_DOC_DATE).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   
   strTmp = SASDGetValue(gSASc, lngSout, "ADJUST_DATE")
   mskDate(CONST_ADJUST_DATE).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   If strTmp <> "" Then
      txtBudgetYear.Text = GetBudgetYear(mskDate(CONST_ADJUST_DATE).Text)
      txtBudgetPeriod.Text = GetPeriod(mskDate(CONST_ADJUST_DATE).Text)
   End If
   
   mStatus = SASDGetValue(gSASc, lngSout, "STATUS")
   lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mStatus)
   
   txtCreateUser.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDateTime.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDateTime.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   'Data Detail
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_PART_TYPE_NAME, "PART_TYPE_NAME")
      Call .SetValue(CONST_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_TOT_STOCK, "TOT_STOCK")
      Call .SetValue(CONST_PART_ADJUST_ID, "PART_ADJ_ID")
      Call .SetValue(CONST_ADJUST_ORDER, "ADJUST_ORDER")
      Call .SetValue(CONST_PART_ID, "PART_ID")
      Call .SetValue(CONST_MAKE_ID, "MAKE_ID")
      Call .SetValue(CONST_PART_TYPE_ID, "PART_TYPE_ID")
      Call .SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_PART_SIZE, "PART_SIZE")
      Call .SetValue(CONST_PART_MODEL, "PART_MODEL")
      Call .SetValue(CONST_ADJUST_TYPE, "ADJUST_TYPE")
      Call .SetValue(CONST_QUANTITY, "QUANTITY")
      Call .SetValue(CONST_PRICE, "PRICE")
      Call .SetValue(CONST_REMARK, "REMARK")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_MAKE_CODE) = .GetValue(CONST_MAKE_CODE)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         pData(CONST_PART_TYPE_NAME) = .GetValue(CONST_PART_TYPE_NAME)
         pData(CONST_PART_CODE) = .GetValue(CONST_PART_CODE)
         pData(CONST_PART_NAME) = .GetValue(CONST_PART_NAME)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_TOT_STOCK) = Format_Number(.GetValue(CONST_TOT_STOCK), 0, True)
         pData(CONST_PART_ADJUST_ID) = .GetValue(CONST_PART_ADJUST_ID)
         pData(CONST_ADJUST_ORDER) = .GetValue(CONST_ADJUST_ORDER)
         pData(CONST_PART_ID) = .GetValue(CONST_PART_ID)
         pData(CONST_MAKE_ID) = .GetValue(CONST_MAKE_ID)
         pData(CONST_PART_TYPE_ID) = .GetValue(CONST_PART_TYPE_ID)
         pData(CONST_PART_TYPE_CODE) = .GetValue(CONST_PART_TYPE_CODE)
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         pData(CONST_PART_SIZE) = .GetValue(CONST_PART_SIZE)
         pData(CONST_PART_MODEL) = .GetValue(CONST_PART_MODEL)
         pData(CONST_ADJUST_TYPE) = .GetValue(CONST_ADJUST_TYPE)
         pData(CONST_ADJUST_TYPE_DESC) = DecodeAdjustType(pData(CONST_ADJUST_TYPE))
         pData(CONST_QUANTITY) = Format_Number(.GetValue(CONST_QUANTITY), 0, True)
         If pData(CONST_ADJUST_TYPE) = CONST_ADJUST_TYPE_PAY Then
            pData(CONST_PRICE) = ""
         Else
            pData(CONST_PRICE) = Format_Number(.GetValue(CONST_PRICE), 2, True)
         End If
         
         pData(CONST_REMARK) = .GetValue(CONST_REMARK)
         
         If mStatus = CONST_ADJUST_DOC_STATUS_C Then
            Select Case pData(CONST_ADJUST_TYPE)
               Case CONST_ADJUST_TYPE_RECEIVE
                  pData(CONST_AFTER_ADJUST_STOCK) = Format_Number(val(Format_Number(pData(CONST_TOT_STOCK), 0, False)) + val(Format_Number(pData(CONST_QUANTITY), 0, False)), 0, True)
               Case CONST_ADJUST_TYPE_PAY
                  pData(CONST_AFTER_ADJUST_STOCK) = Format_Number(val(Format_Number(pData(CONST_TOT_STOCK), 0, False)) - val(Format_Number(pData(CONST_QUANTITY), 0, False)), 0, True)
            End Select
         Else
            pData(CONST_AFTER_ADJUST_STOCK) = ""
         End If
         
         mCArray.Add (pData)
      Next i
      
   End With
   
   mCGridEx.Rebind
   
   GetAdjust = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetAdjust")
   Err.Raise gErrhandler.LastErrNo, "GetAdjust", gErrhandler.LastErrMsg
End Function

Private Function InsertAdjust() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   InsertAdjust = False
   
   strServiceName = "E7_InsAdjust"
   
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
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(CONST_DOC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "ADJUST_TYPE", mCArray(i, CONST_ADJUST_TYPE), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_QUANTITY), 0, False), i - 1) Then GoTo BEFORE_EXIT
         If mCArray(i, CONST_ADJUST_TYPE) = CONST_ADJUST_TYPE_PAY Then
            If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", "0", i - 1) Then GoTo BEFORE_EXIT
         Else
            If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", Format_Number(mCArray(i, CONST_PRICE), 2, False), i - 1) Then GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "REMARK", mCArray(i, CONST_REMARK), i - 1) Then GoTo BEFORE_EXIT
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
   
   InsertAdjust = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertAdjust")
   Err.Raise gErrhandler.LastErrNo, "InsertAdjust", gErrhandler.LastErrMsg
End Function

Private Function UpdateAdjust() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   UpdateAdjust = False
   
   strServiceName = "E7_UpdAdjust"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PART_ADJUST_ID", mPartAdjustID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(CONST_DOC_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "ADJUST_TYPE", mCArray(i, CONST_ADJUST_TYPE), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_QUANTITY), 0, False), i - 1) Then GoTo BEFORE_EXIT
         If mCArray(i, CONST_ADJUST_TYPE) = CONST_ADJUST_TYPE_PAY Then
            If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", "0", i - 1) Then GoTo BEFORE_EXIT
         Else
            If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", Format_Number(mCArray(i, CONST_PRICE), 2, False), i - 1) Then GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "REMARK", mCArray(i, CONST_REMARK), i - 1) Then GoTo BEFORE_EXIT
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
   
   UpdateAdjust = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateAdjust")
   Err.Raise gErrhandler.LastErrNo, "UpdateAdjust", gErrhandler.LastErrMsg
End Function

Private Function DeleteAdjust() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   DeleteAdjust = False
   
   strServiceName = "E7_DelAdjust"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PART_ADJUST_ID", mPartAdjustID) Then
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
   
   DeleteAdjust = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteAdjust")
   Err.Raise gErrhandler.LastErrNo, "DeleteAdjust", gErrhandler.LastErrMsg
End Function

Private Function ApproveAdjust() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   ApproveAdjust = False
   
   strServiceName = "E7_ApproveAdjust"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PART_ADJUST_ID", mPartAdjustID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ADJUST_DATE", DateDMY2YMD(mskDate(CONST_ADJUST_DATE).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg, False)
   
   If lngRetCode = RET_STOCK_NOT_ENOUGH Then
      Dim frm As frmEMSS752
      Set frm = New frmEMSS752
      
      Load frm
      Call frm.Init(lngSout)
      frm.show vbModal
      
      Set frm = Nothing
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   ApproveAdjust = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveAdjust")
   Err.Raise gErrhandler.LastErrNo, "ApproveAdjust", gErrhandler.LastErrMsg
End Function

Private Function CancelAdjust() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   CancelAdjust = False
   
   strServiceName = "E7_CancelAdjust"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PART_ADJUST_ID", mPartAdjustID) Then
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

   If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelAdjust = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelAdjust")
   Err.Raise gErrhandler.LastErrNo, "CancelAdjust", gErrhandler.LastErrMsg
End Function

Private Sub CalculateTotalPrice()
On Error GoTo ErrHandle
   
   Dim totalPrice As Double
   
   If GetLenght(txtQuantity.Text) = 0 Or GetLenght(txtUnitPrice.Text) = 0 Then
      txtTotalPrice.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   totalPrice = CDbl(txtQuantity.Text) * CDbl(txtUnitPrice.Text)
   txtTotalPrice.Text = Format_Number(totalPrice, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotalPrice")
   Err.Raise gErrhandler.LastErrNo, "CalculateTotalPrice", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS719
   Set frm = New frmEMSS719
   
   frm.show vbModal
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNo = frm.DocNo
   
   If Not GetAdjust Then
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

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   ValidateMainData = False
   
   If GetLenght(txtDocNo.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_DOC_DATE).Text, True, , lblDocDate.Caption) Then
      Me.Enabled = True
      If mskDate(CONST_DOC_DATE).Enabled Then
         mskDate(CONST_DOC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Missing_Data, "รายละเอียดการปรับยอด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cmdAddItem.Enabled And cmdAddItem.Visible Then
         cmdAddItem.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mFlagEditForApprove Then
      If Not Validate_Date(mskDate(CONST_ADJUST_DATE).Text, True, , lblAdjustDate.Caption) Then
         Me.Enabled = True
         If mskDate(CONST_ADJUST_DATE).Enabled Then
            mskDate(CONST_ADJUST_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtBudgetYear.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf txtBudgetYear.Text <> GetBudgetYear(mskDate(CONST_ADJUST_DATE).Text) Then
         MsgBox GetMsg(Invalid_Data, lblBudgetYear.Caption, " ปีงบประมาณไม่ตรงกับวันที่ปรับยอด"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtBudgetPeriod.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, lblBudgetPeriod.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtBudgetPeriod.Enabled Then
            txtBudgetPeriod.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf txtBudgetPeriod.Text <> GetPeriod(mskDate(CONST_ADJUST_DATE)) Then
         MsgBox GetMsg(Invalid_Data, lblBudgetPeriod.Caption, " งวดไม่ตรงกับวันที่ปรับยอด"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtBudgetPeriod.Enabled Then
            txtBudgetPeriod.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData(Optional ByVal flagAdd As Boolean = True) As Boolean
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
   
   If flagAdd Then
      For i = 1 To mCArray.ItemCount
         If mPartID = mCArray(i, CONST_PART_ID) Then
            MsgBox GetMsg(Duplicate_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtPartCode.Enabled Then
               txtPartCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      If mPartID <> mCArray(grdData.row, CONST_PART_ID) Then
         For i = 1 To mCArray.ItemCount
            If mPartID = mCArray(i, CONST_PART_ID) Then
               MsgBox GetMsg(Duplicate_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtPartCode.Enabled Then
                  txtPartCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         Next i
      End If
   End If
      
   If optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).value = False And optAdjustType(CONST_OPT_ADJUST_TYPE_PAY).value = False Then
      MsgBox GetMsg(Missing_Data, lblAdjustType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).Enabled Then
         optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).SetFocus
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
   
   If optAdjustType(CONST_OPT_ADJUST_TYPE_RECEIVE).value = True Then
      If GetLenght(txtUnitPrice.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, lblUnitPrice.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtUnitPrice.Enabled Then
            txtUnitPrice.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf CDbl(txtUnitPrice.Text) <= 0 Then
         MsgBox GetMsg(Invalid_Data, lblUnitPrice.Caption, " ราคาต้องมากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtUnitPrice.Enabled Then
            txtUnitPrice.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateSubData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String)
On Error GoTo ErrHandle

   Select Case Status
      Case CONST_ADJUST_DOC_STATUS_O
         DecodeDocStatus = CONST_ADJUST_DOC_STATUS_DESC_O
      Case CONST_ADJUST_DOC_STATUS_C
         DecodeDocStatus = CONST_ADJUST_DOC_STATUS_DESC_C
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeAdjustType(AdjustType As String)
On Error GoTo ErrHandle
   
   Select Case AdjustType
      Case CONST_ADJUST_TYPE_RECEIVE
         DecodeAdjustType = CONST_ADJUST_TYPE_RECEIVE_DESC
      Case CONST_ADJUST_TYPE_PAY
         DecodeAdjustType = CONST_ADJUST_TYPE_PAY_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeAdjustType")
   Err.Raise gErrhandler.LastErrNo, "DecodeAdjustType", gErrhandler.LastErrMsg
End Function
