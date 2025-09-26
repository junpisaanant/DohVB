VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS729 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7425
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7425
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยืนยันการจำหน่าย"
      Height          =   375
      Index           =   0
      Left            =   5810
      TabIndex        =   101
      Top             =   6640
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CommandButton cmdSearch_Doc_no 
      Caption         =   "ค้นหาเลขที่ประกาศ"
      Height          =   375
      Left            =   7600
      TabIndex        =   103
      Top             =   6645
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   45
      TabIndex        =   91
      Top             =   6640
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1170
      TabIndex        =   93
      Top             =   6640
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2310
      TabIndex        =   95
      Top             =   6640
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9470
      TabIndex        =   105
      Top             =   6640
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3440
      TabIndex        =   97
      Top             =   6640
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4570
      TabIndex        =   99
      Top             =   6640
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   45
      TabIndex        =   17
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   4545
         Index           =   0
         Left            =   120
         TabIndex        =   34
         Top             =   1540
         Width           =   11385
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   1275
            Left            =   150
            TabIndex        =   36
            Top             =   3120
            Width           =   11055
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   3210
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   460
               Width           =   375
            End
            Begin VB.CommandButton cmdAddDetail 
               Caption         =   "เพิ่มรายการ"
               Height          =   315
               Left            =   9585
               TabIndex        =   14
               Top             =   75
               Visible         =   0   'False
               Width           =   1230
            End
            Begin VB.CommandButton cmdDeleteDetail 
               Caption         =   "ลบรายการ"
               Height          =   315
               Left            =   9570
               TabIndex        =   16
               Top             =   795
               Visible         =   0   'False
               Width           =   1230
            End
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   9570
               TabIndex        =   15
               Top             =   435
               Visible         =   0   'False
               Width           =   1230
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   315
               Index           =   3
               Left            =   1890
               TabIndex        =   10
               TabStop         =   0   'False
               Top             =   90
               Width           =   375
            End
            Begin VB.CommandButton cmdCancelDetail 
               Caption         =   "ยกเลิกรายการ"
               Height          =   315
               Left            =   9570
               TabIndex        =   38
               Top             =   795
               Visible         =   0   'False
               Width           =   1230
            End
            Begin VB.CommandButton cmdConfirmDetail 
               Caption         =   "บันทึกรายการ"
               Height          =   315
               Left            =   9570
               TabIndex        =   37
               Top             =   435
               Visible         =   0   'False
               Width           =   1230
            End
            Begin EMS.SmartTextBox txtProdNo 
               Height          =   315
               Left            =   1230
               TabIndex        =   11
               TabStop         =   0   'False
               Top             =   460
               Width           =   1950
               _ExtentX        =   3440
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtQuantity 
               Height          =   315
               Left            =   1230
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   840
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtProdName 
               Height          =   315
               Left            =   3600
               TabIndex        =   39
               TabStop         =   0   'False
               Top             =   460
               Width           =   5685
               _ExtentX        =   10028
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
            Begin EMS.SmartTextBox txtUnitCount 
               Height          =   315
               Left            =   3600
               TabIndex        =   40
               TabStop         =   0   'False
               Top             =   840
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   10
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
            Begin EMS.SmartTextBox txtBrandCode 
               Height          =   315
               Left            =   1230
               TabIndex        =   9
               TabStop         =   0   'False
               Top             =   90
               Width           =   630
               _ExtentX        =   1111
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtBrandName 
               Height          =   315
               Left            =   2280
               TabIndex        =   41
               TabStop         =   0   'False
               Top             =   90
               Width           =   7000
               _ExtentX        =   12356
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
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2900
               TabIndex        =   45
               Top             =   900
               Width           =   645
            End
            Begin VB.Label lblQuantity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   690
               TabIndex        =   44
               Top             =   900
               Width           =   495
            End
            Begin VB.Label lblProdNo 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   225
               TabIndex        =   43
               Top             =   520
               Width           =   960
            End
            Begin VB.Label lblBrand 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสยี่ห้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   600
               TabIndex        =   42
               Top             =   150
               Width           =   585
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2805
            Left            =   150
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   240
            Width           =   11085
            _ExtentX        =   19553
            _ExtentY        =   4948
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            ColumnsCount    =   7
            Column(1)       =   "frmEMSS729.frx":0000
            Column(2)       =   "frmEMSS729.frx":0168
            Column(3)       =   "frmEMSS729.frx":02B0
            Column(4)       =   "frmEMSS729.frx":0400
            Column(5)       =   "frmEMSS729.frx":0570
            Column(6)       =   "frmEMSS729.frx":06C4
            Column(7)       =   "frmEMSS729.frx":07E8
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS729.frx":0928
            FormatStyle(2)  =   "frmEMSS729.frx":0A84
            FormatStyle(3)  =   "frmEMSS729.frx":0B34
            FormatStyle(4)  =   "frmEMSS729.frx":0BE8
            FormatStyle(5)  =   "frmEMSS729.frx":0CC0
            FormatStyle(6)  =   "frmEMSS729.frx":0D78
            ImageCount      =   0
            PrinterProperties=   "frmEMSS729.frx":0E58
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   4545
         Index           =   1
         Left            =   120
         TabIndex        =   35
         Top             =   1540
         Width           =   11385
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   5830
            Picture         =   "frmEMSS729.frx":1030
            Style           =   1  'Graphical
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   1155
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   5830
            Picture         =   "frmEMSS729.frx":1730
            Style           =   1  'Graphical
            TabIndex        =   75
            TabStop         =   0   'False
            Top             =   2310
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   2140
            Picture         =   "frmEMSS729.frx":1E30
            Style           =   1  'Graphical
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   1155
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   2140
            Picture         =   "frmEMSS729.frx":2530
            Style           =   1  'Graphical
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   2310
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   2140
            Picture         =   "frmEMSS729.frx":2C30
            Style           =   1  'Graphical
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   3480
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   9855
            Picture         =   "frmEMSS729.frx":3330
            Style           =   1  'Graphical
            TabIndex        =   83
            TabStop         =   0   'False
            Top             =   1155
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   8
            Left            =   9885
            Picture         =   "frmEMSS729.frx":3A30
            Style           =   1  'Graphical
            TabIndex        =   90
            TabStop         =   0   'False
            Top             =   2310
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   1020
            TabIndex        =   51
            Top             =   1155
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
            Left            =   1020
            TabIndex        =   50
            Top             =   780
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
            Left            =   1020
            TabIndex        =   55
            Top             =   1950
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
            Index           =   3
            Left            =   1020
            TabIndex        =   57
            Top             =   2310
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
            Left            =   1020
            TabIndex        =   63
            Top             =   3120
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
            Left            =   1020
            TabIndex        =   65
            Top             =   3480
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
            TabIndex        =   79
            Top             =   780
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
            Left            =   8760
            TabIndex        =   81
            Top             =   1155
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
            TabIndex        =   87
            Top             =   1950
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
            Index           =   8
            Left            =   8775
            TabIndex        =   88
            Top             =   2310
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
            Left            =   1020
            TabIndex        =   49
            Top             =   405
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
            Left            =   1020
            TabIndex        =   53
            Top             =   1590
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
            Left            =   1020
            TabIndex        =   61
            Top             =   2760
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
            TabIndex        =   77
            Top             =   405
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
         Begin EMS.ComboSelect cboHeadOffName 
            Height          =   315
            Left            =   8760
            TabIndex        =   85
            Top             =   1590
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   5
            Left            =   4730
            TabIndex        =   70
            Top             =   1155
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
            Left            =   4730
            TabIndex        =   69
            Top             =   780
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
            Left            =   4730
            TabIndex        =   73
            Top             =   1950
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
            Index           =   6
            Left            =   4730
            TabIndex        =   74
            Top             =   2310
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
            Left            =   4730
            TabIndex        =   68
            Top             =   405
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
            Left            =   4730
            TabIndex        =   72
            Top             =   1590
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
         Begin VB.Label lblStore 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3690
            TabIndex        =   104
            Top             =   465
            Width           =   960
         End
         Begin VB.Label lblStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4050
            TabIndex        =   102
            Top             =   840
            Width           =   600
         End
         Begin VB.Label lblStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4335
            TabIndex        =   100
            Top             =   1215
            Width           =   315
         End
         Begin VB.Label lblHeadStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4335
            TabIndex        =   98
            Top             =   2370
            Width           =   315
         End
         Begin VB.Label lblHeadStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4050
            TabIndex        =   96
            Top             =   2010
            Width           =   600
         End
         Begin VB.Label lblHeadStore 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3840
            TabIndex        =   94
            Top             =   1650
            Width           =   810
         End
         Begin VB.Label lblAudit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   165
            TabIndex        =   92
            Top             =   465
            Width           =   780
         End
         Begin VB.Label lblAuditPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   89
            Top             =   840
            Width           =   600
         End
         Begin VB.Label lblAuditDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   86
            Top             =   1215
            Width           =   315
         End
         Begin VB.Label lblAccDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   84
            Top             =   2370
            Width           =   315
         End
         Begin VB.Label lblAccPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   82
            Top             =   2010
            Width           =   600
         End
         Begin VB.Label lblAcc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   60
            TabIndex        =   80
            Top             =   1650
            Width           =   885
         End
         Begin VB.Label lblSendDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   78
            Top             =   3540
            Width           =   315
         End
         Begin VB.Label lblSenderPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   76
            Top             =   3180
            Width           =   600
         End
         Begin VB.Label lblSender 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   375
            TabIndex        =   66
            Top             =   2820
            Width           =   570
         End
         Begin VB.Label lblApprDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8385
            TabIndex        =   64
            Top             =   1215
            Width           =   315
         End
         Begin VB.Label lblApprPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8100
            TabIndex        =   62
            Top             =   840
            Width           =   600
         End
         Begin VB.Label lblAppr 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8130
            TabIndex        =   60
            Top             =   465
            Width           =   525
         End
         Begin VB.Label lblHeadOff 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้า ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   7410
            TabIndex        =   58
            Top             =   1575
            Width           =   1335
         End
         Begin VB.Label lblHeadOffPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8115
            TabIndex        =   56
            Top             =   2010
            Width           =   600
         End
         Begin VB.Label lblHeadOffDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8400
            TabIndex        =   54
            Top             =   2370
            Width           =   315
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   8865
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   400
         Left            =   60
         TabIndex        =   23
         Top             =   6120
         Width           =   11500
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   40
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
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   40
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
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   40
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
            Left            =   9360
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   40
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
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   180
            TabIndex        =   31
            Top             =   100
            Width           =   435
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   30
            Top             =   100
            Width           =   645
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8400
            TabIndex        =   29
            Top             =   100
            Width           =   885
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5580
            TabIndex        =   28
            Top             =   100
            Width           =   675
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   5190
         TabIndex        =   2
         Top             =   270
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   6210
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   315
         Index           =   2
         Left            =   3750
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTranNo 
         Height          =   315
         Left            =   1725
         TabIndex        =   0
         Top             =   270
         Width           =   1995
         _ExtentX        =   3519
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
      Begin EMS.SmartTextBox txtRound 
         Height          =   315
         Left            =   10120
         TabIndex        =   6
         Top             =   270
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   5190
         TabIndex        =   8
         Top             =   640
         Width           =   5745
         _ExtentX        =   10134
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
      Begin EMS.SmartTextBox txtDOC_NO 
         Height          =   315
         Left            =   1725
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   640
         Width           =   2380
         _ExtentX        =   4207
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtBUDGET_YEAR 
         Height          =   315
         Left            =   10485
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   270
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   150
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   1160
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   7845
         TabIndex        =   4
         Top             =   270
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จำหน่าย"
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
         Left            =   6885
         TabIndex        =   106
         Top             =   330
         Width           =   885
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   7680
         TabIndex        =   48
         Top             =   1250
         Width           =   555
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างถึงเลขที่ประกาศ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   285
         TabIndex        =   32
         Top             =   700
         Width           =   1350
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4470
         TabIndex        =   22
         Top             =   700
         Width           =   675
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "งวด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9780
         TabIndex        =   20
         Top             =   330
         Width           =   270
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4305
         TabIndex        =   19
         Top             =   330
         Width           =   840
      End
      Begin VB.Label lblTranNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบโอนย้ายเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   510
         TabIndex        =   18
         Top             =   330
         Width           =   1125
      End
   End
   Begin EMS.SmartTextBox SmartTextBox3 
      Height          =   315
      Left            =   2580
      TabIndex        =   21
      Top             =   5220
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      InputStyle      =   1
      MaxValue        =   999999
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
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10600
      TabIndex        =   109
      Top             =   6640
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยกเลิกการจำหน่าย"
      Height          =   375
      Index           =   1
      Left            =   5820
      TabIndex        =   108
      Top             =   6640
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10600
      TabIndex        =   107
      Top             =   6640
      Width           =   1100
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS729"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mReport As Object
Private mVSP As SVSP
Private mPassSearch As Boolean
Private mMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Public mLogin As Boolean
Private mLock As clsLockUI
Private mAgrd As CGrdArray
Private mGrdData As CGridEX
Private Const MODULE_NAME = "frmEMSS729"
Private Const FORM_TITLE = "การจำหน่ายอะไหล่"
Private Const SCREEN_ID = "EMSS729"
Private mSCREEN_NO As String

Private Const C_Column = 13
Private Const C_SEQ = 0
Private Const C_QUANTITY = 1
Private Const C_UNIT_SHORT_NAME = 2
Private Const C_MAKE_CODE = 3
Private Const C_PART_CODE = 4
Private Const C_PART_NAME = 5
Private Const C_PRICE = 6
Private Const C_PART_ID = 7
Private Const C_MAKE_ID = 8
Private Const C_MAKE_NAME = 9
Private Const C_UNIT_ID = 10
Private Const C_UNIT_CODE = 11
Private Const C_INDEX = 12

Private Const CS_TRANS_ID = 1
Private Const CS_PART_ID = 1
Private Const CS_PART_CODE = 2
Private Const CS_PART_NAME = 3
Private Const CS_MAKE_ID = 4
Private Const CS_MAKE_CODE = 5
Private Const CS_MAKE_NAME = 6
Private Const CS_UNIT_ID = 7
Private Const CS_UNIT_CODE = 8
Private Const CS_UNIT_SHORT_NAME = 9
Private Const CS_QUANTITY = 10
Private Const CS_PRICE = 11
Private Const CS_TRANS_ORDER_N = 12

Private Const CH_COLUMN = 23
Private Const CH_TRANS_ID = 0
Private Const CH_DOC_NO = 1
Private Const CH_DOC_DATE = 2
Private Const CH_PAYMENT_PERIOD = 3
Private Const CH_F020_ID = 4
Private Const CH_F128_ID = 5
Private Const CH_REF_DOC_NO = 6
Private Const CH_REF_DOC_DATE = 7
Private Const CH_INV_DOC_NO = 8
Private Const CH_INV_DOC_DATE = 9
Private Const CH_SUPPLIER_NAME = 10
Private Const CH_REMARK = 11
Private Const CH_CREATE_USER = 12
Private Const CH_CREATE_DATETIME = 13
Private Const CH_UPDATE_USER = 14
Private Const CH_UPDATE_DATETIME = 15
Private Const CH_FROM_ORG_ID = 16
Private Const CH_FROM_ORG_CODE = 17
Private Const CH_FROM_ORG_NAME = 18
Private Const CH_TO_ORG_ID = 19
Private Const CH_TO_ORG_CODE = 20
Private Const CH_TO_ORG_NAME = 21
Private Const CH_BUDGET_YEAR = 22


Private Const CONST_AUDIT_DATE = 2
Private Const CONST_ACC_DATE = 3
Private Const CONST_SENDER_DATE = 4
Private Const CONST_STORE_DATE = 5
Private Const CONST_HEAD_STORE_DATE = 6
Private Const CONST_APPR_DATE = 7
Private Const CONST_HEAD_OFF_DATE = 8

Private Const CONST_TRANS_DOC_STATUS_OPEN = "O"
Private Const CONST_TRANS_DOC_STATUS_NO = "N"
Private Const CONST_TRANS_DOC_STATUS_YES = "Y"
Private Const CONST_TRANS_DOC_STATUS_DESC_OPEN = "จัดทำเอกสาร"
Private Const CONST_TRANS_DOC_STATUS_DESC_NO = "ตัดอะไหล่จากคลังพัสดุแล้ว"
Private Const CONST_TRANS_DOC_STATUS_DESC_YES = "ตรวจรับแล้ว"

Private mData(0 To CH_COLUMN - 1) As String
Private mServiceName As String
Private mLastTranNo As String
Private mOldProdCode As String
Private mOldBrandCode As String
Private mOldOrg As String
Private mOrgID As Long
Private mSet As Boolean
Private mBuftxttranno As String
Private mMake_ID As String
Private m729_ROUND As String
Private m729_FLAGREC As String
Private m729_DISPOSAL_ID As String
Private m729_PART_P126_ID As String
Private mStatus As String

Private Const MSKDATE_INDEX_AUDIT_NAME = 2
Private Const MSKDATE_INDEX_ACCNAME = 3
Private Const MSKDATE_INDEX_SENDER_NAME = 4
Private Const MSKDATE_INDEX_STORE_NAME = 5
Private Const MSKDATE_INDEX_HEADSTORE_NAME = 6
Private Const MSKDATE_INDEX_APPR_NAME = 7
Private Const MSKDATE_INDEX_HEADOFF_NAME = 8

Private mOld_Doc_no As String
Private mE8DocDate As String
Private wDocState As String
Private wDocNo As String
Private wDocId As String
Private wFlagFrom753 As Boolean

Public Property Let DocState(value As String)
   wDocState = value
End Property

Public Property Let DocNo(value As String)
   wDocNo = value
End Property

Public Property Let DocId(value As String)
   wDocId = value
End Property

Public Property Let FlagFrom753(value As Boolean)
   wFlagFrom753 = value
End Property

Private Sub GetWarningDesc()
On Error GoTo ErrHandle
 
 If wDocState = "D" Then
      mSubMode = Add
      Call SetButton(Add)
      txtDOC_NO.Text = wDocNo
      m729_PART_P126_ID = wDocId
      Call GetPartDisposal
      If grdData.row > 0 Then
         txtBrandCode.Text = mAgrd.Data(grdData.row, C_MAKE_CODE)
         txtBrandName.Text = mAgrd.Data(grdData.row, C_MAKE_NAME)
         txtProdNo.Text = mAgrd.Data(grdData.row, C_PART_CODE)
         txtProdNo.tag = mAgrd.Data(grdData.row, C_PART_ID)
         txtProdName.Text = mAgrd.Data(grdData.row, C_PART_NAME)
         If mAgrd.Data(grdData.row, C_QUANTITY) <> "" Then
            txtQuantity.Text = Format_Number(mAgrd.Data(grdData.row, C_QUANTITY), 0, True)
        Else
           txtQuantity.Text = ""
        End If
         txtUnitCount.Text = mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME)
      End If
 
 ElseIf wDocState = "A" Then
        txtTranNo.Text = wDocNo
        Call SearchOrgTran
        mSubMode = Ready
 End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetWarningDesc")
   Err.Raise gErrhandler.LastErrNo, "GetWarningDesc", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubField()
On Error GoTo ErrHandle
   txtProdNo.Text = ""
   txtProdNo.tag = ""
   txtProdName.Text = ""
   txtBrandCode.Text = ""
   txtBrandName.Text = ""
   txtQuantity.Text = ""
   txtUnitCount.Text = ""
   mMake_ID = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubField")
   Err.Raise gErrhandler.LastErrNo, "ClearSubField", gErrhandler.LastErrMsg
End Sub

Private Sub SetSubAdd()
On Error GoTo ErrHandle
   mSubMode = Add
   grdData.Enabled = False
   txtProdNo.Enabled = True
   cmdView(1).Enabled = True
   txtBrandCode.Enabled = True
   cmdView(3).Enabled = True
   txtQuantity.Enabled = True
   ClearSubField
   
   txtProdNo.SetFocus
'   cmd1.Enabled = False
'   cmd2.Caption = "ตกลง"
'   cmd2.Enabled = True
'   cmd3.Caption = "ยกเลิก"
'   cmd3.Enabled = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubAdd")
   Err.Raise gErrhandler.LastErrNo, "SetSubAdd", gErrhandler.LastErrMsg
End Sub

Private Sub SetSubEdit()
On Error GoTo ErrHandle
   mSubMode = Edit
   grdData.Enabled = False
   txtProdNo.Enabled = True
   cmdView(1).Enabled = True
   txtBrandCode.Enabled = True
   cmdView(3).Enabled = True
   txtQuantity.Enabled = True
   txtProdNo.SetFocus
'   cmd1.Enabled = False
'   cmd2.Caption = "ตกลง"
'   cmd2.Enabled = True
'   cmd3.Caption = "ยกเลิก"
'   cmd3.Enabled = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubEdit")
   Err.Raise gErrhandler.LastErrNo, "SetSubEdit", gErrhandler.LastErrMsg
End Sub

Private Sub cmd1_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call SetSubAdd
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoAddSubData()
On Error GoTo ErrHandle
   Dim pData(0 To C_Column - 1) As String
   If Len(txtProdName.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblProdNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      txtProdNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtBrandName.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBrand.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      txtBrandCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtQuantity.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblQuantity.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   If mAgrd.FindItem(C_INDEX, txtBrandCode.Text & "|" & txtProdNo.Text) > 0 Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายการพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   pData(C_SEQ) = mAgrd.ItemCount + 1
   pData(C_QUANTITY) = Replace(txtQuantity.Text, ",", "")
   pData(C_UNIT_SHORT_NAME) = txtUnitCount.Text
   pData(C_MAKE_CODE) = txtBrandCode.Text
   pData(C_MAKE_NAME) = txtBrandName.Text
   pData(C_PART_CODE) = txtProdNo.Text
   pData(C_PART_ID) = txtProdNo.tag
   pData(C_PART_NAME) = txtProdName.Text
   pData(C_INDEX) = pData(C_MAKE_CODE) & "|" & pData(C_PART_CODE)
   Call mAgrd.Add(pData())
   mGrdData.Rebind
   Call SetSubInit
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoAddSubData")
   Err.Raise gErrhandler.LastErrNo, "DoAddSubData", gErrhandler.LastErrMsg
End Sub

Private Sub DoEditSubData()
On Error GoTo ErrHandle
   Dim pData(0 To C_Column - 1) As String
   Dim LastIndex As Long
   If Len(txtProdName.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblProdNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      txtProdNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtBrandName.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBrand.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      txtBrandCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtQuantity.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblQuantity.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   LastIndex = 0
DOAGAIN:
   LastIndex = mAgrd.FindItem(C_INDEX, txtBrandCode.Text & "|" & txtProdNo.Text, LastIndex)
   If LastIndex > 0 And LastIndex <> grdData.row Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายการพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf LastIndex <> 0 Then
      LastIndex = LastIndex + 1
      GoTo DOAGAIN
   End If
   mAgrd.Data(grdData.row, C_QUANTITY) = Replace(txtQuantity.Text, ",", "")
   mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME) = txtUnitCount.Text
   mAgrd.Data(grdData.row, C_MAKE_CODE) = txtBrandCode.Text
   mAgrd.Data(grdData.row, C_PART_CODE) = txtProdNo.Text
   mAgrd.Data(grdData.row, C_PART_ID) = txtProdNo.tag
   mAgrd.Data(grdData.row, C_PART_NAME) = txtProdName.Text
   mAgrd.Data(grdData.row, C_INDEX) = pData(C_MAKE_CODE) & "|" & pData(C_PART_CODE)
   Call mGrdData.RefreshRowIndex(grdData.row)
   Call SetSubInit
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoEditSubData")
   Err.Raise gErrhandler.LastErrNo, "DoEditSubData", gErrhandler.LastErrMsg
End Sub

Private Sub cmd2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Select Case mSubMode
      Case Initial
         Call SetSubEdit
      Case Add
         Call DoAddSubData
      Case Edit
         Call DoEditSubData
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd3_Click()
On Error GoTo ErrHandle
   If mSubMode = Initial Then
      If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
         If Not mLock.lockUI Then
            Exit Sub
         End If
         Call mAgrd.Remove(grdData.row)
         mGrdData.Rebind
         Call SetSubInit
         GoTo BEFORE_EXIT
      Else
         If Not mLock.lockUI Then
            Exit Sub
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      Call SetSubInit
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearSubField

   cmdAddDetail.Enabled = False
   cmdEditDetail.Visible = False
   cmdDeleteDetail.Visible = False
   
   cmdConfirmDetail.Visible = False
   cmdCancelDetail.Visible = False
   
   Call ClearSubField
   
   If txtBrandCode.Visible And txtBrandCode.Enabled Then
      mLock.UnlockUI
      txtBrandCode.SetFocus
   End If
   
   txtProdNo.Enabled = True
   txtProdNo.Locked = False
   cmdView(1).Enabled = True
   txtBrandCode.Enabled = True
   txtBrandCode.Locked = False
   cmdView(3).Enabled = True
   txtQuantity.Enabled = True
   txtQuantity.Locked = False
   
   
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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearSubField

   cmdAddDetail.Enabled = True
   cmdEditDetail.Visible = False
   cmdDeleteDetail.Visible = False
   
   cmdConfirmDetail.Visible = False
   cmdCancelDetail.Visible = False
   
   If grdData.ItemCount > 0 Then
      cmdEditDetail.Enabled = True
      cmdDeleteDetail.Enabled = True
   
      grdData.row = grdData.ItemCount
      Call SelectData
   Else
      
      txtProdNo.Enabled = True
      txtProdNo.Locked = True
      cmdView(1).Enabled = False
      txtBrandCode.Enabled = True
      txtBrandCode.Locked = True
      cmdView(3).Enabled = False
      txtQuantity.Enabled = True
      txtQuantity.Locked = True
   
      If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
         mLock.UnlockUI
         cmdAddDetail.SetFocus
      End If
      
   End If
   
'   txtProdNo.Enabled = True
'   txtProdNo.Locked = True
'   cmdView(1).Enabled = False
'   txtBrandCode.Enabled = True
'   txtBrandCode.Locked = True
'   cmdView(3).Enabled = False
'   txtQuantity.Enabled = True
'   txtQuantity.Locked = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirmDetail_Click()
On Error GoTo ErrHandle
Dim iNo As Long
Dim iRow As Long
Dim pData() As String
Dim strTemp As String
Dim i As Long

   If Not mLock.lockUI Then
      Exit Sub
   End If

   
   
   '############################# Check Validate ###########################
   If Trim$(txtBrandName.Text) = "" Then
       Call GetResMsg(0, GetMsg(Missing_Data, lblBrand.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtBrandCode.Enabled Then
          mLock.UnlockUI
          txtBrandCode.SetFocus
       End If
       GoTo BEFORE_EXIT
   End If
   If Trim$(txtProdName.Text) = "" Then
       Call GetResMsg(0, GetMsg(Missing_Data, lblProdNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtProdName.Enabled Then
          mLock.UnlockUI
          txtProdName.SetFocus
       End If
       GoTo BEFORE_EXIT
   End If
   If Trim$(txtQuantity.Text) = "" Then
       Call GetResMsg(0, GetMsg(Missing_Data, lblQuantity.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtQuantity.Enabled Then
          mLock.UnlockUI
          txtQuantity.SetFocus
       End If
       GoTo BEFORE_EXIT
   End If
   If Format_Number(Trim$(txtQuantity.Text), 2, False) = "0.00" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", "กรุณาระบุมากกว่าศูนย์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtQuantity.Enabled = True
      txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '############################# Check Validate ###########################
   
   iRow = grdData.ItemCount
   '####################### Check Dupplicate in grdData ####################
   If iRow > 0 Then
         For i = 1 To iRow
            If (mAgrd(i, C_PART_NAME) = Trim$(txtProdName.Text) And _
                mAgrd(i, C_MAKE_NAME) = Trim$(txtBrandName.Text)) Then
               Call MsgBox(GetMsg(Duplicate_Data, "ยี่ห้อ และ หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION)
               If txtBrandCode.Enabled Then
                  mLock.UnlockUI
                  txtBrandCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         Next i
   End If
   '####################### Check Dupplicate in grdData ####################



   ReDim pData(C_Column - 1) As String
         
   If mAgrd(iRow, C_SEQ) = "" Then
      iNo = 0
   Else
      iNo = CLng(mAgrd(iRow, C_SEQ))
   End If
   
   pData(C_SEQ) = CStr(iNo + 1)
   pData(C_QUANTITY) = Replace(txtQuantity.Text, ",", "")
   pData(C_UNIT_SHORT_NAME) = txtUnitCount.Text
   pData(C_MAKE_CODE) = txtBrandCode.Text
   pData(C_MAKE_NAME) = txtBrandName.Text
   pData(C_PART_CODE) = txtProdNo.Text
   pData(C_PART_ID) = txtProdNo.tag
   pData(C_PART_NAME) = txtProdName.Text
   pData(C_INDEX) = pData(C_MAKE_CODE) & "|" & pData(C_PART_CODE)
   Call mAgrd.Add(pData())
   
   mGrdData.Rebind
   grdData.row = iRow + 1
   Call SetSubInit
   ClearSubField
   If txtBrandCode.Enabled Then
      txtBrandCode.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirmDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(index))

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   Dim pErlngSout As Long
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not mLock.lockUI Then
         Exit Sub
      End If
      If Not E7_DelTransOrg(pErlngSout) Then
         GoTo BEFORE_EXIT
      End If
      Call ClearField
      mSubMode = Initial
      Call SetButton(Initial)
   Else
      If Not mLock.lockUI Then
         Exit Sub
      End If
      GoTo BEFORE_EXIT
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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
Dim iRow As Long
Dim i As Long
Dim lCol As Long
Dim lRow As Long
Dim numRow As Long
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
  
   '############################# Check Validate ###########################
   If (Trim$(txtBrandName.Text) = "" Or _
       Trim$(txtProdName.Text) = "" Or _
       Trim$(txtQuantity.Text) = "") Then
       
       If grdData.ItemCount <= 0 Then
          Call GetResMsg(0, "ไม่มีข้อมูลที่ต้องการลบ", , vbExclamation, MSG_TITLE_EXCLAMATION)
       Else
       
          If Trim$(txtBrandCode.Text) <> "" Then
             Call GetResMsg(0, GetMsg(Missing_Data, lblBrand.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
             If txtBrandCode.Enabled Then
                mLock.UnlockUI
                txtBrandCode.SetFocus
             End If
              GoTo BEFORE_EXIT
          End If
          If Trim$(txtProdNo.Text) <> "" Then
              Call GetResMsg(0, GetMsg(Missing_Data, lblProdNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
              If txtProdName.Enabled Then
                 mLock.UnlockUI
                 txtProdName.SetFocus
              End If
              GoTo BEFORE_EXIT
          End If
       
          Call GetResMsg(0, "กรุณาเลือกข้อมูลที่ต้องการลบ", , vbExclamation, MSG_TITLE_EXCLAMATION)
       End If
       
       GoTo BEFORE_EXIT
       
   End If
   '############################# Check Validate ###########################
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
         
   iRow = grdData.row
   numRow = grdData.ItemCount
   
   If MsgBox("ต้องการลบข้อมูลหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   mAgrd.Remove grdData.RowIndex(iRow)
   
   For i = 1 To numRow - 1
         mAgrd(i, C_SEQ) = i
   Next i
   
   mGrdData.Rebind
   
   If grdData.ItemCount = 0 Then
      Call ClearSubField
      
      txtProdNo.Enabled = True
      txtProdNo.Locked = True
      cmdView(1).Enabled = False
      txtBrandCode.Enabled = True
      txtBrandCode.Locked = True
      cmdView(3).Enabled = False
      txtQuantity.Enabled = True
      txtQuantity.Locked = True
      
      cmdEditDetail.Enabled = False
      cmdDeleteDetail.Enabled = False
      
   Else
      grdData.row = 1
      txtBrandCode.Text = mAgrd.Data(grdData.row, C_MAKE_CODE)
      txtBrandName.Text = mAgrd.Data(grdData.row, C_MAKE_NAME)
      txtProdNo.Text = mAgrd.Data(grdData.row, C_PART_CODE)
      txtProdNo.tag = mAgrd.Data(grdData.row, C_PART_ID)
      txtProdName.Text = mAgrd.Data(grdData.row, C_PART_NAME)
      If mAgrd.Data(grdData.row, C_QUANTITY) <> "" Then
         txtQuantity.Text = Format_Number(mAgrd.Data(grdData.row, C_QUANTITY), 0, True)
      Else
         txtQuantity.Text = ""
      End If
      txtUnitCount.Text = mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME)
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
Dim iRow As Long
Dim i As Long
Dim pData(0 To C_Column - 1) As String

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   '############################# Check Validate ###########################
   If (Trim$(txtBrandName.Text) = "" Or _
       Trim$(txtProdName.Text) = "" Or _
       Trim$(txtQuantity.Text) = "") Then
       
       If grdData.ItemCount <= 0 Then
          Call GetResMsg(0, "ไม่มีข้อมูลที่ต้องการแก้ไข", , vbExclamation, MSG_TITLE_EXCLAMATION)
       Else
       
          If Trim$(txtBrandCode.Text) <> "" Then
             Call GetResMsg(0, GetMsg(Missing_Data, lblBrand.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
             If txtBrandCode.Enabled Then
                mLock.UnlockUI
                txtBrandCode.SetFocus
             End If
              GoTo BEFORE_EXIT
          End If
          If Trim$(txtProdNo.Text) <> "" Then
              Call GetResMsg(0, GetMsg(Missing_Data, lblProdNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
              If txtProdName.Enabled Then
                 mLock.UnlockUI
                 txtProdName.SetFocus
              End If
              GoTo BEFORE_EXIT
          End If
       
          Call GetResMsg(0, "กรุณาเลือกข้อมูลที่ต้องการแก้ไข", , vbExclamation, MSG_TITLE_EXCLAMATION)
       End If
       
       GoTo BEFORE_EXIT
       
   End If
   '############################# Check Validate ###########################
   
'   iRow = grdData.ItemCount
'   '####################### Check Dupplicate in grdData ####################
'   If iRow > 0 Then
'         For i = 1 To iRow
'            If (mAgrd(i, C_PART_NAME) = Trim$(txtProdName.Text) And _
'                mAgrd(i, C_MAKE_NAME) = Trim$(txtBrandName.Text)) Then
'               Call MsgBox(GetMsg(Duplicate_Data, "ยี่ห้อ และ หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION)
'               If txtBrandCode.Enabled Then
'                  mLock.UnlockUI
'                  txtBrandCode.SetFocus
'               End If
'               GoTo BEFORE_EXIT
'            End If
'         Next i
'   End If
'   '####################### Check Dupplicate in grdData ####################
   
   
   
   iRow = grdData.row
     
   mAgrd.Data(grdData.row, C_QUANTITY) = Replace(txtQuantity.Text, ",", "")
   mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME) = txtUnitCount.Text
   mAgrd.Data(grdData.row, C_MAKE_CODE) = txtBrandCode.Text
   mAgrd.Data(grdData.row, C_PART_CODE) = txtProdNo.Text
   mAgrd.Data(grdData.row, C_PART_ID) = txtProdNo.tag
   mAgrd.Data(grdData.row, C_PART_NAME) = txtProdName.Text
   mAgrd.Data(grdData.row, C_INDEX) = pData(C_MAKE_CODE) & "|" & pData(C_PART_CODE)
   Call mGrdData.RefreshRowIndex(grdData.row)
   Call SetSubInit
   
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
   
   If wFlagFrom753 Then
      Call frmEMSS753.RefreshData
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Public Function Login() As Boolean
   Login = True
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim sData As clsF126
   Dim mReport As clsRptEMSF103
   Set mReport = New clsRptEMSF103
   Set sData = initF126
   
   mReport.C_FORM_NUMBER = CONST_F126_PART_DISPOSAL_FORM
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
   Set mReport.SetF126 = sData
   
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hWnd, True)
   End If
   
BEFORE_EXIT:
   Set mVSP = Nothing
   Set mReport = Nothing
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

Private Function initF126() As clsF126
On Error GoTo ErrHandle

   Dim sData As clsF126
   Dim detail As clsF126Detail
   Set sData = New clsF126
   Set detail = New clsF126Detail
   Dim i As Long
   
   Call sData.Initialize
   
   sData.setAuditDate = DateDMY2YMD(mskDate(CONST_AUDIT_DATE).Text)
   sData.setAuditName = cboAuditName.Text
   sData.setAccDate = DateDMY2YMD(mskDate(CONST_ACC_DATE).Text)
   sData.setAccName = cboAccName.Text
   sData.setApprDate = DateDMY2YMD(mskDate(CONST_APPR_DATE).Text)
   sData.setApprName = cboApprName.Text
   sData.setHeadOffDate = DateDMY2YMD(mskDate(CONST_HEAD_OFF_DATE).Text)
   sData.setHeadOffName = cboHeadOffName.Text
   sData.setHeadOffPos = txtHeadOffPosition.Text
   sData.setHeadStoredate = DateDMY2YMD(mskDate(CONST_HEAD_STORE_DATE).Text)
   sData.setHeadStoreName = cboHeadStoreName.Text
   sData.setSenderDate = DateDMY2YMD(mskDate(CONST_SENDER_DATE).Text)
   sData.setSenderName = cboSenderName.Text
   sData.setStoreDate = DateDMY2YMD(mskDate(CONST_STORE_DATE).Text)
   sData.setStoreName = cboStoreName.Text
   
   sData.setCurrentPage = 1
   sData.setIsShowMoney = True
   sData.setDohNo = ""
   sData.setDocType = CONST_DOCTYPE_ITEM
   sData.setNewOrgCode = mData(CH_TO_ORG_CODE)
   sData.setNewOrgName = mData(CH_TO_ORG_NAME)
   sData.setOldOrgCode = mData(CH_FROM_ORG_CODE)
   sData.setOldOrgName = mData(CH_FROM_ORG_NAME)
   sData.setDocNo = txtTranNo.Text
   sData.setDocDate = DateDMY2YMD(mskDate(1).Text)
   sData.setOtherDocNo = txtDOC_NO.Text
   sData.setOtherDocDate = DateDMY2YMD(mE8DocDate)
   sData.setPaymentPeriod = GetPeriod(mskDate(1).Text)
   
   For i = 1 To mAgrd.ItemCount
      Set detail = New clsF126Detail
      detail.setUnit = mAgrd(i, C_UNIT_SHORT_NAME)
      detail.setMakeCode = mAgrd(i, C_MAKE_CODE)
      detail.setDOHCode = mAgrd(i, C_PART_CODE)
      detail.setDetail = mAgrd(i, C_PART_NAME)
      detail.setItemCount = mAgrd(i, C_QUANTITY)
      detail.setAmount = mAgrd(i, C_PRICE)
      Call sData.AddDetail(detail)
   Next i
   

   Set initF126 = sData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initF126")
   Err.Raise gErrhandler.LastErrNo, "initF126", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

''21/10/2004
''   frmEMSS715.TranType = "D"
''   frmEMSS715.ServiceOption = "F"
''   frmEMSS715.lE8_DOC_NO = "Y"
''   frmEMSS715.Show vbModal
''   If Not frmEMSS715.Cancel Then
''      mBuftxttranno = ""
''      txtTranNo.Text = frmEMSS715.TranNo
''      Call SearchOrgTran
''      mBuftxttranno = Trim$(txtTranNo.Text)
''      m729_FLAGREC = frmEMSS715.FlagRec
''      If m729_FLAGREC = "Y" Then
''         cmdEdit.Enabled = False
''         cmdDelete.Enabled = False
''      End If
''      mBuftxttranno = Trim$(txtTranNo.Text)
''   End If
   
   frmEMSS715.TranType = "D"
   frmEMSS715.ServiceOption = "F"
   frmEMSS715.show vbModal
   If Not frmEMSS715.Cancel Then
      txtTranNo.Text = frmEMSS715.TranNo
      Call SearchOrgTran
      mBuftxttranno = Trim$(txtTranNo.Text)
   End If
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS715)
   Set frmEMSS715 = Nothing
   
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS715)
   Set frmEMSS715 = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SearchOrgTran()
On Error GoTo ErrHandle
   Dim pErlngSout As Long
   Dim tmpOrg As String
   If E7_GetTransOrg(pErlngSout) Then
      'mskDate.Text = BCDate(UserDate(mData(CH_DOC_DATE), True))
      mskDate(0).Text = ThaiDate(mData(CH_DOC_DATE))
      
      m729_ROUND = mData(CH_PAYMENT_PERIOD)
            
      txtRemark.Text = mData(CH_REMARK)
      txtCreateUser.Text = mData(CH_CREATE_USER)
      'txtCreateDateTime.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), False))
      txtCreateDateTime.Text = ThaiDate(mData(CH_CREATE_DATETIME))
      txtUpdateUser.Text = mData(CH_UPDATE_USER)
      'txtUpdateDateTime.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), False))
      txtUpdateDateTime.Text = ThaiDate(mData(CH_UPDATE_DATETIME))
   
      txtBrandCode.Text = mAgrd.Data(grdData.row, C_MAKE_CODE)
      txtBrandName.Text = mAgrd.Data(grdData.row, C_MAKE_NAME)
      txtProdNo.Text = mAgrd.Data(grdData.row, C_PART_CODE)
      txtProdNo.tag = mAgrd.Data(grdData.row, C_PART_ID)
      txtProdName.Text = mAgrd.Data(grdData.row, C_PART_NAME)
      If mAgrd.Data(grdData.row, C_QUANTITY) <> "" Then
         txtQuantity.Text = Format_Number(mAgrd.Data(grdData.row, C_QUANTITY), 0, True)
      Else
         txtQuantity.Text = ""
      End If
      txtUnitCount.Text = mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME)
      mSubMode = Initial
      mOld_Doc_no = Trim$(txtTranNo.Text)
      Call SetButton(Ready)
   Else
      mOld_Doc_no = ""
      Call ClearField("txtTranNo")
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchOrgTran")
   Err.Raise gErrhandler.LastErrNo, "SearchOrgTran", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Doc_no_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim blnNotEditData As Boolean
Dim s_BUDGET_YEAR As String, s_DOC_NO As String
Dim s_DOC_DATE As String, s_DISPOSAL_ID As String
Dim s_CREATE_USER As String, s_CREATE_DATETIME As String
Dim s_UPDATE_USER As String, s_UPDATE_DATETIME As String
Dim s_PART_P126_ID As String
Dim ErlngSout As Long

   frmEMSS730.gDISPOSAL_METHOD_ID = ""
   frmEMSS730.show vbModal
   If frmEMSS730.gConfirm Then
      s_BUDGET_YEAR = frmEMSS730.gBUDGET_YEAR
      s_DOC_NO = frmEMSS730.gDOC_NO
      s_DOC_DATE = frmEMSS730.gDOC_DATE
      s_DISPOSAL_ID = frmEMSS730.gDISPOSAL_ID
      s_PART_P126_ID = frmEMSS730.gPART_P126_ID
      s_CREATE_USER = frmEMSS730.gCREATE_USER
      s_CREATE_DATETIME = frmEMSS730.gCREATE_DATETIME
      s_UPDATE_USER = frmEMSS730.gUPDATE_USER
      s_UPDATE_DATETIME = frmEMSS730.gUPDATE_DATETIME
      
      m729_DISPOSAL_ID = s_DISPOSAL_ID
      m729_PART_P126_ID = s_PART_P126_ID
      txtDOC_NO.Text = s_DOC_NO
      
      '05/08/04
      Call GetPartDisposal
      If grdData.row > 0 Then
         txtBrandCode.Text = mAgrd.Data(grdData.row, C_MAKE_CODE)
         txtBrandName.Text = mAgrd.Data(grdData.row, C_MAKE_NAME)
         txtProdNo.Text = mAgrd.Data(grdData.row, C_PART_CODE)
         txtProdNo.tag = mAgrd.Data(grdData.row, C_PART_ID)
         txtProdName.Text = mAgrd.Data(grdData.row, C_PART_NAME)
         If mAgrd.Data(grdData.row, C_QUANTITY) <> "" Then
            txtQuantity.Text = Format_Number(mAgrd.Data(grdData.row, C_QUANTITY), 0, True)
      Else
         txtQuantity.Text = ""
      End If
      txtUnitCount.Text = mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME)
      
      
      
      If txtTranNo.Enabled Then
         mLock.UnlockUI
         txtTranNo.SetFocus
      End If
   End If
      '05/08/04
      
   End If
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS730)
   Set frmEMSS730 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Doc_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetPartDisposal() As Boolean
On Error GoTo ErrHandle

   Dim lngSout As Long
   Dim lngSin As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sService_option As String
   Dim pData() As String
   Dim i As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim cls As clsPipeData
   Dim strTemp As String

   GetPartDisposal = False

   If Trim$(m729_PART_P126_ID) = "" Then GoTo BEFORE_EXIT
   
   lngSin = gSASc.SASDAlloc
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_P126_ID", m729_PART_P126_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E7_GetPartDisposal", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   txtDOC_NO.Text = SASDGetValue(gSASc, lngSout, "DOC_NO")
   m729_PART_P126_ID = SASDGetValue(gSASc, lngSout, "PART_P126_ID")
   txtTranNo.Text = SASDGetValue(gSASc, lngSout, "P126_DOC_NO")
   strTemp = SASDGetValue(gSASc, lngSout, "P126_DOC_DATE")
   If strTemp <> "" Then
      mskDate(0).Text = ThaiDate(strTemp)
   End If
   strTemp = SASDGetValue(gSASc, lngSout, "DISPOSAL_DATE")
   If strTemp <> "" Then
       mskDate(1).Text = ThaiDate(strTemp)
   End If
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
   
   cboAuditName.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_NAME")
   txtAuditPosition.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_AUDIT_DATE")
   mskDate(2).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboAccName.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_NAME")
   txtAccPosition.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_ACC_DATE")
   mskDate(3).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboSenderName.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_NAME")
   txtSenderPosition.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_SENDER_DATE")
   mskDate(4).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_NAME")
   txtApprPosition.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_APPR_DATE")
   mskDate(5).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboHeadOffName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_NAME")
   txtHeadOffPosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_DATE")
   mskDate(6).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_NAME")
   txtStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_STORE_DATE")
   mskDate(7).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboHeadStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_NAME")
   txtHeadStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_DATE")
   mskDate(8).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   Rowcount = val(sData)
   
   ReDim pData(C_Column - 1) As String
   Set cls = New clsPipeData
    
    With cls
      
      If Not .Init(gSASc, ColumnPipe, Rowcount, C_Column, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(C_MAKE_ID, "MAKE_ID")
      Call .SetValue(C_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(C_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(C_PART_ID, "PART_ID")
      Call .SetValue(C_PART_CODE, "PART_CODE")
      Call .SetValue(C_PART_NAME, "PART_NAME")
      Call .SetValue(C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(C_QUANTITY, "QUANTITY")
      Call .SetValue(C_PRICE, "PRICE_SALES")
      
      mAgrd.Clear
      For i = 1 To Rowcount
         pData(C_SEQ) = i
         pData(C_MAKE_ID) = .GetValue(C_MAKE_ID)
         pData(C_MAKE_CODE) = .GetValue(C_MAKE_CODE)
         pData(C_MAKE_NAME) = .GetValue(C_MAKE_NAME)
         pData(C_PART_ID) = .GetValue(C_PART_ID)
         pData(C_PART_CODE) = .GetValue(C_PART_CODE)
         pData(C_PART_NAME) = .GetValue(C_PART_NAME)
         pData(C_UNIT_SHORT_NAME) = .GetValue(C_UNIT_SHORT_NAME)
         pData(C_QUANTITY) = Format_Number(.GetValue(C_QUANTITY), 0, True)
         pData(C_PRICE) = Format_Number(.GetValue(C_PRICE), 2, True)
         
         mAgrd.Add pData
      
      Next i
   
   End With
   
   mGrdData.Rebind

GetPartDisposal = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPartDisposal")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdUpdateStatus_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case mStatus
      Case CONST_TRANS_DOC_STATUS_OPEN
         If MsgBox(GetMsg(Confirmation, "ยืนยันการจำหน่าย "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not ApproveTransOrg Then
             GoTo BEFORE_EXIT
         End If
      Case CONST_TRANS_DOC_STATUS_NO
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการจำหน่าย "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CancelTransOrg Then
             GoTo BEFORE_EXIT
         End If
   End Select
   
   Call SearchOrgTran
   
   Call SetButton(Ready)
   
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

Private Sub cmdView_Click(index As Integer)
On Error GoTo ErrHandle
   Dim Frm As Object
   Dim sData As String
   Select Case index
      Case 0
         Set Frm = New frmEMSS728
         Frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
'         Frm.gService_Type = "D"
         'Frm.gAmphur_Level = "N"
         'Frm.gSTATUS = "Y"
         Frm.show vbModal
         
         If Not Frm.SelectCancel Then
            mBuftxttranno = ""
            mOrgID = Frm.gORG_ID
            sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
            m729_FLAGREC = frmEMSS715.FlagRec
            If m729_FLAGREC = "Y" Then
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
            End If
            mBuftxttranno = Trim$(txtTranNo.Text)
         End If
         
         Unload Frm
      Case 1
         Dim Data As Collection
         Set Frm = New frmEMSS721
         Frm.lMAKE_CODE = Trim$(txtBrandCode.Text)
         Set Data = New Collection
         Frm.show vbModal
         If Frm.Choose Then
            Set Data = Frm.ColClsInventory
            mOldProdCode = Data.Item(1).PartCode
            txtProdNo.Text = Data.Item(1).PartCode
            txtProdNo.tag = Data.Item(1).PartID
            txtProdName.Text = Data.Item(1).PartName
            mOldBrandCode = Data.Item(1).MakeCode
            txtBrandCode.Text = Data.Item(1).MakeCode
            txtBrandName.Text = Data.Item(1).MakeName
            txtUnitCount.Text = Data.Item(1).UnitName
'         Else
'            mLock.UnlockUI
'            If txtProdNo.Visible And txtProdName.Enabled Then
'               txtProdNo.SetFocus
'            End If
         End If
         Set Data = Nothing
         Unload Frm
      Case 2
         frmEMSS715.TranType = "D"
         frmEMSS715.ServiceOption = "F"
         frmEMSS715.show vbModal
         If Not frmEMSS715.Cancel Then
            txtTranNo.Text = frmEMSS715.TranNo
            Call SearchOrgTran
            mBuftxttranno = Trim$(txtTranNo.Text)
         End If
         Screen.MousePointer = vbDefault
         Call Unload(frmEMSS715)
         Set frmEMSS715 = Nothing
      Case 3
'         Dim cls1 As clsMake
'         Set Frm = New frmEMSS721
'         'Set cls1 = New clsMake
'         'Set Frm.ColClsMake = cls1
'
'         Frm.Show vbModal
'         If Frm.Choose Then
'            txtBrandCode.Text = Frm.gMAKE_CODE
'            txtBrandName.Text = Frm.gMAKE_NAME
'         End If
'         Set cls1 = Nothing

         frmEMSS722.SCREENNO = SCREEN_ID
         frmEMSS722.show vbModal
                  
         If frmEMSS722.Choose Then
            txtBrandCode.Text = frmEMSS722.MakeCode
            txtBrandName.Text = frmEMSS722.MakeName
            Call E6_GetMake
            Unload frmEMSS722
         Else
            mLock.UnlockUI
            If txtBrandCode.Visible And txtBrandCode.Enabled Then
               txtBrandCode.SetFocus
            End If
            Unload frmEMSS722
            GoTo BEFORE_EXIT
         End If
         
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E7_GetTransOrg(ByRef ErlngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim strTmp As String
Dim sService_option As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim tmpStatus As String
Dim pData() As String
Dim pData2(C_Column - 1) As String
Dim i As Long
Dim blnCondition As Boolean
   mPassSearch = False
   For i = LBound(mData()) To UBound(mData)
      mData(i) = ""
   Next i
   mAgrd.Clear
   
   sService_option = "F"
      
   E7_GetTransOrg = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc

   If Not sCode = "" Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
   '05/08/04
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", "D") Then GoTo BEFORE_EXIT
   '05/08/04
   
   mServiceName = "E7_GetTransOrg"

   If Not CallService(gSASc, "E7_GetTransOrg", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(lngSout, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mGrdData.Rebind
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(lngSout, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   Rowcount = val(sData)
   
   mData(CH_TRANS_ID) = gSASc.SASDGetValue(lngSout, "TRANS_ID")
   mData(CH_DOC_NO) = gSASc.SASDGetValue(lngSout, "DOC_NO")
   mData(CH_DOC_DATE) = gSASc.SASDGetValue(lngSout, "DOC_DATE")
   mData(CH_BUDGET_YEAR) = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   mData(CH_PAYMENT_PERIOD) = gSASc.SASDGetValue(lngSout, "PAYMENT_PERIOD")
   mData(CH_F020_ID) = gSASc.SASDGetValue(lngSout, "F020_ID")
   mData(CH_F128_ID) = gSASc.SASDGetValue(lngSout, "F128_ID")
   mData(CH_REF_DOC_NO) = gSASc.SASDGetValue(lngSout, "REF_DOC_NO")
   mData(CH_REF_DOC_DATE) = gSASc.SASDGetValue(lngSout, "REF_DOC_DATE")
   mData(CH_INV_DOC_NO) = gSASc.SASDGetValue(lngSout, "INV_DOC_NO")
   mData(CH_INV_DOC_DATE) = gSASc.SASDGetValue(lngSout, "INV_DOC_DATE")
   mData(CH_SUPPLIER_NAME) = gSASc.SASDGetValue(lngSout, "SUPPLIER_NAME")
   mData(CH_REMARK) = gSASc.SASDGetValue(lngSout, "REMARK")
   mData(CH_CREATE_USER) = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   mData(CH_CREATE_DATETIME) = gSASc.SASDGetValue(lngSout, "CREATE_DATETIME")
   mData(CH_UPDATE_USER) = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   mData(CH_UPDATE_DATETIME) = gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME")
   mData(CH_FROM_ORG_ID) = gSASc.SASDGetValue(lngSout, "FROM_ORG_ID")
   mData(CH_FROM_ORG_CODE) = gSASc.SASDGetValue(lngSout, "FROM_ORG_CODE")
   mData(CH_FROM_ORG_NAME) = gSASc.SASDGetValue(lngSout, "FROM_ORG_NAME")
   mData(CH_TO_ORG_ID) = gSASc.SASDGetValue(lngSout, "TO_ORG_ID")
   mData(CH_TO_ORG_CODE) = gSASc.SASDGetValue(lngSout, "TO_ORG_CODE")
   mData(CH_TO_ORG_NAME) = gSASc.SASDGetValue(lngSout, "TO_ORG_NAME")
   
   txtDOC_NO.Text = gSASc.SASDGetValue(lngSout, "E8_DOC_NO")
   mE8DocDate = ThaiDate(SASDGetValue(gSASc, lngSout, "E8_DOC_DATE"))
   
   strTmp = SASDGetValue(gSASc, lngSout, "TRANS_DATE")
   mskDate(1).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   If mskDate(1).Text <> gConstMskDate Then
      txtBUDGET_YEAR.Text = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
      txtRound.Text = SASDGetValue(gSASc, lngSout, "PAYMENT_PERIOD")
   Else
      txtBUDGET_YEAR.Text = ""
      txtRound.Text = ""
   End If
   
   
   
   
   cboAuditName.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_NAME")
   txtAuditPosition.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_AUDIT_DATE")
   mskDate(2).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboAccName.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_NAME")
   txtAccPosition.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_ACC_DATE")
   mskDate(3).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboSenderName.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_NAME")
   txtSenderPosition.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_SENDER_DATE")
   mskDate(4).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_NAME")
   txtStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_STORE_DATE")
   mskDate(5).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_NAME")
   txtHeadStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_DATE")
   mskDate(6).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_NAME")
   txtApprPosition.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_APPR_DATE")
   mskDate(7).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadOffName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_NAME")
   txtHeadOffPosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_DATE")
   mskDate(8).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   mStatus = SASDGetValue(gSASc, lngSout, "FLAG_REC")
   lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mStatus)
   
   For i = 0 To Rowcount - 1
      pData = Split(SASDGetValue_Array(gSASc, lngSout, "RECORD", i), "|")

      pData2(C_SEQ) = pData(CS_TRANS_ORDER_N)
      pData2(C_QUANTITY) = pData(CS_QUANTITY)
      pData2(C_UNIT_SHORT_NAME) = pData(CS_UNIT_SHORT_NAME)
      pData2(C_MAKE_CODE) = pData(CS_MAKE_CODE)
      pData2(C_PART_CODE) = pData(CS_PART_CODE)
      pData2(C_PART_NAME) = pData(CS_PART_NAME)
      pData2(C_PART_ID) = pData(CS_PART_ID)
      pData2(C_MAKE_ID) = pData(CS_MAKE_ID)
      pData2(C_MAKE_NAME) = pData(CS_MAKE_NAME)
      pData2(C_UNIT_ID) = pData(CS_UNIT_ID)
      pData2(C_UNIT_CODE) = pData(CS_UNIT_CODE)
      If pData(CS_PRICE) <> "" Then
         pData2(C_PRICE) = Format_Number(pData(CS_PRICE), 2, True)
      Else
         pData2(C_PRICE) = ""
      End If
      Call mAgrd.Add(pData2())
   Next
   mPassSearch = True
   mGrdData.Rebind
   E7_GetTransOrg = True
   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_GetTransOrg")
   Err.Raise gErrhandler.LastErrNo, "E7_GetTransOrg", gErrhandler.LastErrMsg
End Function

Private Function E7_InsTransOrg(ByRef ErlngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim tmpStatus As String
Dim pData() As String
Dim pData2(C_Column - 1) As String
Dim i As Long
Dim blnCondition As Boolean
Dim tmpMonth As Long
Dim tmpYear As Long
Dim tmpDate As String
   E7_InsTransOrg = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", txtTranNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "TO_ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "REMARK", txtRemark.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "PART_DISPOSAL_ID", m729_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_P126_ID", m729_PART_P126_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "D") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID_COUNT", grdData.ItemCount) Then GoTo BEFORE_EXIT
   For i = 0 To grdData.ItemCount - 1
      If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mAgrd.Data(i + 1, C_PART_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mAgrd.Data(i + 1, C_QUANTITY), 0, False), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "PRICE_SALES", Format_Number(mAgrd.Data(i + 1, C_PRICE), 2, False), i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(7).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(8).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   mServiceName = "E7_InsTransOrg"

   If Not CallService(gSASc, "E7_InsTransOrg", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   

'   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
'   Rowcount = val(sData)
'
'   mData(CH_TRANS_ID) = gSASc.SASDGetValue(lngSout, "TRANS_ID")
'   mData(CH_DOC_NO) = gSASc.SASDGetValue(lngSout, "DOC_NO")
'   mData(CH_DOC_DATE) = gSASc.SASDGetValue(lngSout, "DOC_DATE")
'   mData(CH_PAYMENT_PERIOD) = gSASc.SASDGetValue(lngSout, "PAYMENT_PERIOD")
'   mData(CH_F020_ID) = gSASc.SASDGetValue(lngSout, "F020_ID")
'   mData(CH_F128_ID) = gSASc.SASDGetValue(lngSout, "F128_ID")
'   mData(CH_REF_DOC_NO) = gSASc.SASDGetValue(lngSout, "REF_DOC_NO")
'   mData(CH_REF_DOC_DATE) = gSASc.SASDGetValue(lngSout, "REF_DOC_DATE")
'   mData(CH_INV_DOC_NO) = gSASc.SASDGetValue(lngSout, "INV_DOC_NO")
'   mData(CH_INV_DOC_DATE) = gSASc.SASDGetValue(lngSout, "INV_DOC_DATE")
'   mData(CH_SUPPLIER_NAME) = gSASc.SASDGetValue(lngSout, "SUPPLIER_NAME")
'   mData(CH_REMARK) = gSASc.SASDGetValue(lngSout, "REMARK")
'   mData(CH_CREATE_USER) = gSASc.SASDGetValue(lngSout, "CREATE_USER")
'   mData(CH_CREATE_DATETIME) = gSASc.SASDGetValue(lngSout, "CREATE_DATETIME")
'   mData(CH_UPDATE_USER) = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
'   mData(CH_UPDATE_DATETIME) = gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME")
'   mData(CH_FROM_ORG_ID) = gSASc.SASDGetValue(lngSout, "FROM_ORG_ID")
'   mData(CH_FROM_ORG_CODE) = gSASc.SASDGetValue(lngSout, "FROM_ORG_CODE")
'   mData(CH_FROM_ORG_NAME) = gSASc.SASDGetValue(lngSout, "FROM_ORG_NAME")
'   mData(CH_TO_ORG_ID) = gSASc.SASDGetValue(lngSout, "TO_ORG_ID")
'   mData(CH_TO_ORG_CODE) = gSASc.SASDGetValue(lngSout, "TO_ORG_CODE")
'   mData(CH_TO_ORG_NAME) = gSASc.SASDGetValue(lngSout, "TO_ORG_NAME")
'
'   mskDate(0).Text = ThaiDate(mData(CH_DOC_DATE))
'
'   If gCurrBudgetEquipType = gBudgetType.NonGov_Code Then 'F
'      txtRound.Text = mData(CH_PAYMENT_PERIOD)
'   ElseIf gCurrBudgetEquipType = gBudgetType.Gov_Code Then 'B
'      txtRound.Text = mData(CH_PAYMENT_PERIOD)
'   End If
'
'   txtRemark.Text = mData(CH_REMARK)
'   txtCreateUser.Text = mData(CH_CREATE_USER)
'   txtCreateDateTime.Text = ThaiDate(mData(CH_CREATE_DATETIME))
'   txtUpdateUser.Text = mData(CH_UPDATE_USER)
'   txtUpdateDateTime.Text = ThaiDate(mData(CH_UPDATE_DATETIME))
'
'   txtBrandcode.Text = mAgrd.data(grdData.row, C_MAKE_CODE)
'   txtBrandName.Text = mAgrd.data(grdData.row, C_MAKE_CODE)
'   txtProdNo.Text = mAgrd.data(grdData.row, C_PART_CODE)
'   txtProdName.Text = mAgrd.data(grdData.row, C_PART_NAME)
'   If mAgrd.data(grdData.row, C_QUANTITY) <> "" Then
'      txtQuantity.Text = Format_Number(mAgrd.data(grdData.row, C_QUANTITY), 0, True)
'   Else
'      txtQuantity.Text = ""
'   End If
'   txtUnitCount.Text = mAgrd.data(grdData.row, C_UNIT_SHORT_NAME)
'
'   mAgrd.Clear
'   For i = 0 To Rowcount - 1
'      pData = Split(SASDGetValue_Array(gSASc, lngSout, "RECORD", i), "|")
'      pData2(C_SEQ) = i + 1
'      'pData2(C_SEQ) = pData(CS_TRANS_ORDER_N)
'      pData2(C_QUANTITY) = pData(CS_QUANTITY)
'      pData2(C_UNIT_SHORT_NAME) = pData(CS_UNIT_SHORT_NAME)
'      pData2(C_MAKE_CODE) = pData(CS_MAKE_CODE)
'      pData2(C_PART_CODE) = pData(CS_PART_CODE)
'      pData2(C_PART_NAME) = pData(CS_PART_NAME)
'      pData2(C_PART_ID) = pData(CS_PART_ID)
'      pData2(C_MAKE_ID) = pData(CS_MAKE_ID)
'      pData2(C_MAKE_NAME) = pData(CS_MAKE_NAME)
'      pData2(C_UNIT_ID) = pData(CS_UNIT_ID)
'      pData2(C_UNIT_CODE) = pData(CS_UNIT_CODE)
'      If pData(CS_PRICE) <> "" Then
'         pData2(C_PRICE) = Format_Number(pData(CS_PRICE), 2, True)
'      Else
'         pData2(C_PRICE) = ""
'      End If
'      Call mAgrd.Add(pData2())
'   Next
'
'   mGrdData.Rebind
   E7_InsTransOrg = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E7_InsTransOrg")
   Err.Raise gErrhandler.LastErrNo, "E7_InsTransOrg", gErrhandler.LastErrMsg
End Function

Private Function E7_UpdTransOrg(ByRef ErlngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sData As String
Dim pMsg As String
Dim pMsgThai As String
Dim sCode As String, sName As String, sHaveLike As String
Dim blnCondition As Boolean
Dim strTemp As String

   E7_UpdTransOrg = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc

   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F128_ID", mData(CH_F128_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mData(CH_FROM_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", txtTranNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "TO_ORG_ID", mData(CH_TO_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REMARK", txtRemark.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_ID_COUNT", "0") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(7).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(8).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
      
   mServiceName = "E7_UpdTransOrg"
   
    If Not CallService(gSASc, "E7_UpdTransOrg", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   E7_UpdTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E7_UpdTransOrg")
   Err.Raise gErrhandler.LastErrNo, "E7_UpdTransOrg", gErrhandler.LastErrMsg
End Function

Private Function E7_DelTransOrg(ByRef ErlngSout As Long) As Boolean
On Error GoTo ErrHandle

   Dim lngSout As Long
   Dim lngSin As Long
   Dim sData As String
   Dim sCode As String, sName As String
   Dim blnCondition As Boolean
   Dim pMsgThai As String
   Dim pMsg As String
   E7_DelTransOrg = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc

   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mData(CH_FROM_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
      
   mServiceName = "E7_DelTransOrg"
   
   If Not CallService(gSASc, "E7_DelTransOrg", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   E7_DelTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E7_DelTransOrg")
   Err.Raise gErrhandler.LastErrNo, "E7_DelTransOrg", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = FORM_TITLE

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   mOld_Doc_no = ""

   If Not mSet Then
      mSet = True
      txtTranNo.SetFocus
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   
   Dim i As Integer
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSearch_Doc_no.tag = "SEARCH_DOC_NO"
   cmdUpdateStatus(0).tag = "APPROVE"
   cmdUpdateStatus(1).tag = "CANCEL-APPROVE"
   
   Call InitForm_Style(Me, True, True)

   Call InitGrid

   grdData.AllowEdit = False

   
   mAgrd.Clear
   mGrdData.Rebind
   mSubMode = Initial
   Call SetButton(Initial)
   mBuftxttranno = ""
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   SmartTab.AddMenu "รายการพัสดุ"
   SmartTab.AddMenu "ข้อมูลการลงนาม"
   SmartTab.ShowMenu
   SmartTab.Selected(0) = True
   
   
   Call ClearField
   Call ClearSubField
'   Call SetButton(Initial)
   Call SetTagPermission(Me)
   
   cboAuditName.Clone = gCboOfficer
   cboAuditName.LockLevel = cbsOffice
   
   cboAccName.Clone = gCboOfficer
   cboAccName.LockLevel = cbsOffice
   
   cboSenderName.Clone = gCboOfficer
   cboSenderName.LockLevel = cbsOffice
   
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
   
   cboHeadOffName.Clone = gCboOfficer
   cboHeadOffName.LockLevel = cbsOffice
   
   cboStoreName.Clone = gCboOfficer
   cboStoreName.LockLevel = cbsOffice
   
   cboHeadStoreName.Clone = gCboOfficer
   cboHeadStoreName.LockLevel = cbsOffice
   
   If wFlagFrom753 Then
      Call GetWarningDesc
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mGrdData = New CGridEX
Set mAgrd = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter) 'C_SEQ
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'C_QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignLeft) 'C_UNIT_SHORT_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter) 'C_MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 6, jgexAlignLeft) 'C_PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 6, jgexAlignLeft) 'C_PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight) 'C_PRICE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_MAKE_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_UNIT_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_INDEX
      
   m_TotalWidth = 25

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd, , False)
   Call mGrdData.Rebind

   mGrdData.AutoSortColumn = False
   mGrdData.NotColumnResize = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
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
   mSubMode = Add
   Call SetButton(Add)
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
   Select Case mMode
      Case Add
         Call ClearField
         
         mSubMode = Initial
         Call SetButton(Initial)
      Case Edit
         Call ClearField("txtTranNo")
         txtTranNo.Text = mLastTranNo
         mLastTranNo = ""
         Call SearchOrgTran
         mBuftxttranno = Trim$(txtTranNo.Text)
         
         mSubMode = Initial
         Call SetButton(Ready)
   End Select
   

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   mSubMode = Edit
   Call SetButton(Edit)
   cmdAddDetail.Enabled = False
   cmdEditDetail.Enabled = False
   cmdDeleteDetail.Enabled = False
   txtBrandCode.Enabled = False
   txtProdNo.Enabled = False
   txtQuantity.Enabled = False
   cmdView(1).Enabled = False
   cmdView(3).Enabled = False
   cmdDate(0).Enabled = True
   mskDate(0).Enabled = True
   mLastTranNo = Trim$(txtTranNo.Text)
   If grdData.ItemCount > 0 Then
      grdData.row = 1
   End If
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
Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   Validate = False
   
   If Len(txtTranNo.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTranNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call CtrlSetFocus(txtTranNo)
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่เอกสาร", True, True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(mskDate(0))
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(1).Text, True, , "วันที่จำหน่าย", True, True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(mskDate(1))
      GoTo BEFORE_EXIT
   End If
'   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เอกสาร", "วันที่จำหน่าย") Then
'      mLock.UnlockUI
'      Call CtrlSetFocus(mskDate(0))
'      GoTo BEFORE_EXIT
'   End If
   
   If mAgrd.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   'ผู้ตรวจทาน
   If GetLenght(cboAuditName.Text) > 0 Or GetLenght(txtAuditPosition.Text) > 0 Or mskDate(CONST_AUDIT_DATE).Text <> gConstMskDate Then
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
      
      If Not ValidateMaskedDate(mskDate(CONST_AUDIT_DATE), "วันที่ลงชื่อผู้ตรวจทาน", True, 1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้ลงบัญชีจ่าย
   If GetLenght(cboAccName.Text) > 0 Or GetLenght(txtAccPosition.Text) > 0 Or mskDate(CONST_ACC_DATE).Text <> gConstMskDate Then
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
      
      If Not ValidateMaskedDate(mskDate(CONST_ACC_DATE), "วันที่ลงชื่อผู้ลงบัญชีจ่าย", True, 1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้ส่งมอบ
   If GetLenght(cboSenderName.Text) > 0 Or GetLenght(txtSenderPosition.Text) > 0 Or mskDate(CONST_SENDER_DATE).Text <> gConstMskDate Then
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
      
      If Not ValidateMaskedDate(mskDate(CONST_SENDER_DATE), "วันที่ลงชื่อผู้ส่งมอบ", True, 1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'เจ้าหน้าที่พัสดุ
   If GetLenght(cboStoreName.Text) > 0 Or GetLenght(txtStorePosition.Text) > 0 Or mskDate(CONST_STORE_DATE).Text <> gConstMskDate Then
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
      
      If Not ValidateMaskedDate(mskDate(CONST_STORE_DATE), "วันที่ลงชื่อเจ้าหน้าที่พัสดุ", True, 2) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'หัวหน้าพัสดุ
   If GetLenght(cboHeadStoreName.Text) > 0 Or GetLenght(txtHeadStorePosition.Text) > 0 Or mskDate(CONST_HEAD_STORE_DATE).Text <> gConstMskDate Then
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
      
      If Not ValidateMaskedDate(mskDate(CONST_HEAD_STORE_DATE), "วันที่ลงชื่อหัวหน้าพัสดุ", True, 2) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้อนุมัติ
   If GetLenght(cboApprName.Text) > 0 Or GetLenght(txtApprPosition.Text) > 0 Or mskDate(CONST_APPR_DATE).Text <> gConstMskDate Then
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
      
      If Not ValidateMaskedDate(mskDate(CONST_APPR_DATE), "วันที่ลงชื่อผู้อนุมัติ", True, 1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'หัวหน้าหน่วยงาน
   If GetLenght(cboHeadOffName.Text) > 0 Or GetLenght(txtHeadOffPosition.Text) > 0 Or mskDate(CONST_HEAD_OFF_DATE).Text <> gConstMskDate Then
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
      
      If Not ValidateMaskedDate(mskDate(CONST_HEAD_OFF_DATE), "วันที่ลงชื่อหัวหน้าหน่วยงาน", True, 1) Then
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
   
   Validate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim iRow As Long
   Dim pErlngSout As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If Not Validate Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount > 0 Then
      iRow = grdData.row
   End If
   
   If mMode = Add Then
      If Not E7_InsTransOrg(pErlngSout) Then
         If grdData.ItemCount > 0 Then
            grdData.row = iRow
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf mMode = Edit Then
      If Not E7_UpdTransOrg(pErlngSout) Then
'         txtTranNo.Text = mLastTranNo
'         mLastTranNo = ""
'         mBuftxttranno = Trim$(txtTranNo.Text)
         GoTo BEFORE_EXIT
      End If
   End If
   
   cmdAddDetail.Visible = False
   cmdAddDetail.Enabled = False
   cmdEditDetail.Visible = False
   cmdEditDetail.Enabled = False
   cmdDeleteDetail.Visible = False
   cmdDeleteDetail.Enabled = False
   If cmdConfirmDetail.Visible Then cmdConfirmDetail.Visible = False
   If cmdCancelDetail.Visible Then cmdCancelDetail.Visible = False
   
   Call SearchOrgTran
   
   mSubMode = Ready
   Call SetButton(Ready)
   
   mBuftxttranno = Trim$(txtTranNo.Text)
   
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

Private Sub SetSubInit()
On Error GoTo ErrHandle
   'mSubMode = Initial
   'grdData.Enabled = True
''   txtProdNo.Enabled = False
''   cmdView(1).Enabled = False
''   txtBrandCode.Enabled = False
''   cmdView(3).Enabled = False
''   txtQuantity.Enabled = False
'   cmd1.Visible = True
'   cmd1.Enabled = True
   If mAgrd.ItemCount > 0 Then
'      cmd2.Caption = "แก้ไข"
'      cmd2.Enabled = True
'      cmd3.Caption = "ลบ"
'      cmd3.Enabled = True
      txtBrandCode.Text = mAgrd.Data(grdData.row, C_MAKE_CODE)
      txtBrandName.Text = mAgrd.Data(grdData.row, C_MAKE_NAME)
      txtProdNo.Text = mAgrd.Data(grdData.row, C_PART_CODE)
      txtProdNo.tag = mAgrd.Data(grdData.row, C_PART_ID)
      txtProdName.Text = mAgrd.Data(grdData.row, C_PART_NAME)
      'txtQUANTITY.Text = mAgrd.data(grdData.Row, C_QUANTITY)
      
      If mAgrd.Data(grdData.row, C_QUANTITY) <> "" Then
         txtQuantity.Text = Format_Number(mAgrd.Data(grdData.row, C_QUANTITY), 0, True)
      Else
         txtQuantity.Text = ""
      End If
      
      txtUnitCount.Text = mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME)
   Else
'      cmd2.Enabled = False
'      cmd3.Enabled = False
      txtBrandCode.Text = ""
      txtBrandName.Text = ""
      txtProdNo.Text = ""
      txtProdNo.tag = ""
      txtProdName.Text = ""
      txtQuantity.Text = ""
      txtUnitCount.Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubInit")
   Err.Raise gErrhandler.LastErrNo, "SetSubInit", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   mMode = p_iActMode
    Select Case p_iActMode
        Case Initial
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAdd.Visible = True
            cmdSearch.Visible = True
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdExit.Visible = True
            
            cmdSearch_Doc_no.Enabled = False
            cmdSearch_Doc_no.Visible = False
            
            txtTranNo.Enabled = True
            
            mskDate(0).Enabled = False
            txtRound.Enabled = False
            txtRemark.Enabled = False
            txtProdNo.Enabled = False
            txtBrandCode.Enabled = False
            txtQuantity.Enabled = False
            
            cmdView(2).Enabled = True
            cmdDate(0).Enabled = False
            cmdView(1).Enabled = False
            cmdView(3).Enabled = False
            
            mskDate(1).Enabled = False
            cmdDate(1).Enabled = False
            
            If mPassSearch Then
               cmdEdit.Visible = True
               cmdDelete.Visible = True
               cmdPrint.Visible = True
            Else
               cmdEdit.Visible = False
               cmdDelete.Visible = False
               cmdPrint.Visible = False
            End If
            grdData.Enabled = True
            

            cmdAddDetail.Enabled = False
            cmdEditDetail.Enabled = False
            cmdDeleteDetail.Enabled = False
            
            cmdConfirmDetail.Visible = False
            cmdCancelDetail.Visible = False
            
            Call SetMode(Me, IIf(mPassSearch, Ready, Initial))
            cmdView(2).Enabled = cmdSearch.Enabled
            txtTranNo.Enabled = True
            
            If Me.Visible Then
               txtTranNo.SetFocus
            End If
            
            cboAuditName.Enabled = False
            txtAuditPosition.Enabled = False
            mskDate(2).Enabled = False
            cmdDate(2).Enabled = False
            
            cboAccName.Enabled = False
            txtAccPosition.Enabled = False
            mskDate(3).Enabled = False
            cmdDate(3).Enabled = False
            
            cboSenderName.Enabled = False
            txtSenderPosition.Enabled = False
            mskDate(4).Enabled = False
            cmdDate(4).Enabled = False
            
            cboStoreName.Enabled = False
            txtStorePosition.Enabled = False
            mskDate(5).Enabled = False
            cmdDate(5).Enabled = False
            
            cboHeadStoreName.Enabled = False
            txtHeadStorePosition.Enabled = False
            mskDate(6).Enabled = False
            cmdDate(6).Enabled = False
            
            cboApprName.Enabled = False
            txtApprPosition.Enabled = False
            mskDate(7).Enabled = False
            cmdDate(7).Enabled = False
            
            cboHeadOffName.Enabled = False
            txtHeadOffPosition.Enabled = False
            mskDate(8).Enabled = False
            cmdDate(8).Enabled = False
            
            cmdUpdateStatus(0).Visible = False
            cmdUpdateStatus(1).Visible = False
            
        Case Add
            Call ClearField
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdSearch_Doc_no.Enabled = cBoolTag(cmdSearch_Doc_no.tag)
            cmdSearch_Doc_no.Visible = True
            
            cmdAdd.Visible = True
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            ''grdData.Enabled = False
            ClearField
            
            txtTranNo.Enabled = True
            
            cmdDate(0).Enabled = True
            ''cmdView(1).Enabled = False
            cmdView(2).Enabled = False
            ''cmdView(3).Enabled = False
            
            mskDate(0).Enabled = True
            txtRound.Enabled = False
            txtRemark.Enabled = True
            mskDate(1).Enabled = True
            cmdDate(1).Enabled = True
            
            ''txtProdNo.Enabled = False
            ''txtBrandCode.Enabled = False
            ''txtQuantity.Enabled = False
            
            If Not wFlagFrom753 Then txtTranNo.SetFocus
            
            cmdAddDetail.Enabled = True
            cmdEditDetail.Enabled = True
            cmdDeleteDetail.Enabled = True
            
            cmdConfirmDetail.Visible = False
            cmdCancelDetail.Visible = False
                    
            
            If grdData.ItemCount > 0 Then
                  txtProdNo.Enabled = True
                  'txtProdNo.Locked = True
                  cmdView(1).Enabled = True
                  txtBrandCode.Enabled = True
                  'txtBrandCode.Locked = True
                  cmdView(3).Enabled = True
                  txtQuantity.Enabled = True
                  'txtQuantity.Locked = True
                  grdData.row = 1
                  Call SelectData
            Else
                  txtProdNo.Enabled = True
                  txtProdNo.Locked = True
                  cmdView(1).Enabled = False
                  txtBrandCode.Enabled = True
                  txtBrandCode.Locked = True
                  cmdView(3).Enabled = False
                  txtQuantity.Enabled = True
                  txtQuantity.Locked = True
                  cmdEditDetail.Enabled = False
                  cmdDeleteDetail.Enabled = False
            End If
            ClearSubField
            
            cboAuditName.Enabled = True
            txtAuditPosition.Enabled = True
            mskDate(2).Enabled = True
            cmdDate(2).Enabled = True
            
            cboAccName.Enabled = True
            txtAccPosition.Enabled = True
            mskDate(3).Enabled = True
            cmdDate(3).Enabled = True
            
            cboSenderName.Enabled = True
            txtSenderPosition.Enabled = True
            mskDate(4).Enabled = True
            cmdDate(4).Enabled = True
            
            cboStoreName.Enabled = True
            txtStorePosition.Enabled = True
            mskDate(5).Enabled = True
            cmdDate(5).Enabled = True
            
            cboHeadStoreName.Enabled = True
            txtHeadStorePosition.Enabled = True
            mskDate(6).Enabled = True
            cmdDate(6).Enabled = True
            
            cboApprName.Enabled = True
            txtApprPosition.Enabled = True
            mskDate(7).Enabled = True
            cmdDate(7).Enabled = True
            
            cboHeadOffName.Enabled = True
            txtHeadOffPosition.Enabled = True
            mskDate(8).Enabled = True
            cmdDate(8).Enabled = True
            
            Call mAgrd.Clear
            Call mGrdData.Rebind
            Call SetSubInit
            
            cmdUpdateStatus(0).Visible = False
            cmdUpdateStatus(1).Visible = False
            
        Case Edit
            mLastTranNo = txtTranNo.Text
            
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdSearch_Doc_no.Enabled = False
            cmdSearch_Doc_no.Visible = False
            
            cmdAdd.Visible = False
            cmdEdit.Visible = True
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            
            txtTranNo.Enabled = True
            
            cmdDate(0).Enabled = False
            ''cmdView(1).Enabled = False
            cmdView(2).Enabled = False
            ''cmdView(3).Enabled = False
            
            mskDate(0).Enabled = False
            txtRound.Enabled = False
            txtRemark.Enabled = True
            
            mskDate(1).Enabled = False
            cmdDate(1).Enabled = False
            
            ''txtProdNo.Enabled = False
            ''txtBrandCode.Enabled = False
            ''txtQuantity.Enabled = False
            
            cmdAddDetail.Enabled = True
            cmdEditDetail.Enabled = True
            cmdDeleteDetail.Enabled = True
            cmdAddDetail.Enabled = True
            cmdEditDetail.Enabled = True
            cmdDeleteDetail.Enabled = True
            txtProdNo.Enabled = True
            cmdView(1).Enabled = True
            txtBrandCode.Enabled = True
            cmdView(3).Enabled = True
            txtQuantity.Enabled = True
            
            cmdConfirmDetail.Visible = False
            cmdCancelDetail.Visible = False
            
            'ClearSubField
            
            cboAuditName.Enabled = True
            txtAuditPosition.Enabled = True
            mskDate(2).Enabled = True
            cmdDate(2).Enabled = True
            
            cboAccName.Enabled = True
            txtAccPosition.Enabled = True
            mskDate(3).Enabled = True
            cmdDate(3).Enabled = True
            
            cboSenderName.Enabled = True
            txtSenderPosition.Enabled = True
            mskDate(4).Enabled = True
            cmdDate(4).Enabled = True
            
            cboStoreName.Enabled = True
            txtStorePosition.Enabled = True
            mskDate(5).Enabled = True
            cmdDate(5).Enabled = True
            
            cboHeadStoreName.Enabled = True
            txtHeadStorePosition.Enabled = True
            mskDate(6).Enabled = True
            cmdDate(6).Enabled = True
            
            cboApprName.Enabled = True
            txtApprPosition.Enabled = True
            mskDate(7).Enabled = True
            cmdDate(7).Enabled = True
            
            cboHeadOffName.Enabled = True
            txtHeadOffPosition.Enabled = True
            mskDate(8).Enabled = True
            cmdDate(8).Enabled = True
            
            cmdUpdateStatus(0).Visible = False
            cmdUpdateStatus(1).Visible = False
        
        Case Ready
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            cmdSave.Enabled = False
            cmdCancel.Enabled = False
            cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
            
            cmdSearch_Doc_no.Enabled = False
            cmdSearch_Doc_no.Visible = False
            
            cmdAdd.Visible = True
            cmdEdit.Visible = True
            cmdDelete.Visible = True
            cmdSearch.Visible = True
            cmdPrint.Visible = True
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdExit.Visible = True
            ''grdData.Enabled = False
            txtTranNo.Enabled = True
            
            ''cmdView(1).Enabled = False
            cmdView(2).Enabled = False
            ''cmdView(3).Enabled = False
            
            mskDate(0).Enabled = False
            txtRound.Enabled = False
            txtRemark.Enabled = False
            cmdDate(0).Enabled = False
            mskDate(1).Enabled = False
            cmdDate(1).Enabled = False
            
            ''txtProdNo.Enabled = False
            ''txtBrandCode.Enabled = False
            ''txtQuantity.Enabled = False
            
             If Not wFlagFrom753 Then txtTranNo.SetFocus
            
            cmdAddDetail.Visible = False
            cmdAddDetail.Enabled = False
            cmdEditDetail.Visible = False
            cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = False
            cmdDeleteDetail.Enabled = False
            If cmdConfirmDetail.Visible Then cmdConfirmDetail.Visible = False
            If cmdCancelDetail.Visible Then cmdCancelDetail.Visible = False
            txtProdNo.Enabled = False
            cmdView(1).Enabled = False
            txtBrandCode.Enabled = False
            cmdView(3).Enabled = False
            txtQuantity.Enabled = False
            
            cmdConfirmDetail.Visible = False
            cmdCancelDetail.Visible = False
            
            cmdView(2).Enabled = True
            
            cboAuditName.Enabled = False
            txtAuditPosition.Enabled = False
            mskDate(2).Enabled = False
            cmdDate(2).Enabled = False
            
            cboAccName.Enabled = False
            txtAccPosition.Enabled = False
            mskDate(3).Enabled = False
            cmdDate(3).Enabled = False
            
            cboSenderName.Enabled = False
            txtSenderPosition.Enabled = False
            mskDate(4).Enabled = False
            cmdDate(4).Enabled = False
            
            cboStoreName.Enabled = False
            txtStorePosition.Enabled = False
            mskDate(5).Enabled = False
            cmdDate(5).Enabled = False
            
            cboHeadStoreName.Enabled = False
            txtHeadStorePosition.Enabled = False
            mskDate(6).Enabled = False
            cmdDate(6).Enabled = False
            
            cboApprName.Enabled = False
            txtApprPosition.Enabled = False
            mskDate(7).Enabled = False
            cmdDate(7).Enabled = False
            
            cboHeadOffName.Enabled = False
            txtHeadOffPosition.Enabled = False
            mskDate(8).Enabled = False
            cmdDate(8).Enabled = False
            
            Select Case mStatus
               Case CONST_TRANS_DOC_STATUS_OPEN
                  cmdUpdateStatus(0).Visible = True
                  cmdUpdateStatus(1).Visible = False
                  cmdUpdateStatus(0).Enabled = cBoolTag(cmdUpdateStatus(0).tag)
                  
                  cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
                  cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
               Case CONST_TRANS_DOC_STATUS_NO
                  cmdUpdateStatus(0).Visible = False
                  cmdUpdateStatus(1).Visible = True
                  cmdUpdateStatus(1).Enabled = cBoolTag(cmdUpdateStatus(1).tag)
                  
                  cmdEdit.Enabled = False
                  cmdDelete.Enabled = False
               Case Else
                  cmdUpdateStatus(0).Visible = True
                  cmdUpdateStatus(1).Visible = False
                  cmdUpdateStatus(0).Enabled = False
                  
            End Select
        
        Case Else
            'MsgBox "NO CASE"

   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub ClearField(Optional ByVal exOption As String)
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> exOption Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   mPassSearch = False
   m729_DISPOSAL_ID = ""
   m729_PART_P126_ID = ""
   lblStatus.Caption = "สถานะ -"
   
   mAgrd.Clear
   mGrdData.Rebind
   
   Call ClearSubField
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdData = Nothing
   Set frmEMSS729 = Nothing
'   frmMainMenu.show

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
'   If grdData.ItemCount > 0 Then
'      txtBrandCode.Text = mAgrd.data(grdData.Row, C_MAKE_CODE)
'      txtBrandName.Text = mAgrd.data(grdData.Row, C_MAKE_NAME)
'      txtProdNo.Text = mAgrd.data(grdData.Row, C_PART_CODE)
'      txtProdName.Text = mAgrd.data(grdData.Row, C_PART_NAME)
'
'      If mAgrd.data(grdData.Row, C_QUANTITY) <> "" Then
'         txtQuantity.Text = Format_Number(mAgrd.data(grdData.Row, C_QUANTITY), 0, True)
'      Else
'         txtQuantity.Text = ""
'      End If
'
'      txtUnitCount.Text = mAgrd.data(grdData.Row, C_UNIT_SHORT_NAME)
'   End If

   Call SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub SelectData()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      txtBrandCode.Text = mAgrd.Data(grdData.row, C_MAKE_CODE)
      txtBrandName.Text = mAgrd.Data(grdData.row, C_MAKE_NAME)
      txtProdNo.Text = mAgrd.Data(grdData.row, C_PART_CODE)
      txtProdNo.tag = mAgrd.Data(grdData.row, C_PART_ID)
      txtProdName.Text = mAgrd.Data(grdData.row, C_PART_NAME)
      
      If mAgrd.Data(grdData.row, C_QUANTITY) <> "" Then
         txtQuantity.Text = Format_Number(mAgrd.Data(grdData.row, C_QUANTITY), 0, True)
      Else
         txtQuantity.Text = ""
      End If
      
      txtUnitCount.Text = mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME)
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_Click()
On Error GoTo ErrHandle
   
   If grdData.row > 0 Then
      txtBrandCode.Text = mAgrd.Data(grdData.row, C_MAKE_CODE)
      txtBrandName.Text = mAgrd.Data(grdData.row, C_MAKE_NAME)
      txtProdNo.Text = mAgrd.Data(grdData.row, C_PART_CODE)
      txtProdNo.tag = mAgrd.Data(grdData.row, C_PART_ID)
      txtProdName.Text = mAgrd.Data(grdData.row, C_PART_NAME)
      If mAgrd.Data(grdData.row, C_QUANTITY) <> "" Then
         txtQuantity.Text = Format_Number(mAgrd.Data(grdData.row, C_QUANTITY), 0, True)
      Else
         txtQuantity.Text = ""
      End If
      txtUnitCount.Text = mAgrd.Data(grdData.row, C_UNIT_SHORT_NAME)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function E6_GetPart() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sPCode As String
Dim sMID As String

   E6_GetPart = False

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   sMID = mMake_ID
   sPCode = Trim$(txtProdNo.Text)
   
   'input Data
   If Trim$(txtProdNo.tag) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", txtProdNo.tag) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", sMID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetInventory", lngSin, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   
      
   txtProdName.Text = gSASc.SASDGetValue(lngOutCode, "PART_NAME[0]")
   txtProdNo.tag = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   txtUnitCount.Text = gSASc.SASDGetValue(lngOutCode, "UNIT_SHORT_NAME[0]")
      
   E6_GetPart = True

   Call gSASc.SASDFree(lngSin)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_GetPart")
   Err.Raise gErrhandler.LastErrNo, "E6_GetPart", gErrhandler.LastErrMsg
End Function

Private Function E6_GetMake() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sID As String
Dim o_Make As clsMake

   E6_GetMake = False
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   sID = Trim$(txtBrandCode.Text)
   'input Data
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetMake", lngSin, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   mMake_ID = gSASc.SASDGetValue(lngOutCode, "MAKE_ID[0]")
   txtBrandCode.Text = gSASc.SASDGetValue(lngOutCode, "MAKE_CODE[0]")
   txtBrandName.Text = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")
   
   E6_GetMake = True

   Call gSASc.SASDFree(lngSin)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_GetMake")
   Err.Raise gErrhandler.LastErrNo, "E6_GetMake", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(index As Integer)
   Dim strTemp As String
   Dim i As Long
   
   If index = 1 Then
      If Not Validate_Date(mskDate(index).Text, True, , , False, False) Then
         txtRound.Text = ""
         txtBUDGET_YEAR.Text = ""
         GoTo BEFORE_EXIT
      End If
      
      txtRound.Text = GetPeriod_FromDate(mskDate(index).Text)
      strTemp = CStr(GetBudgetYear(mskDate(index).Text))
      txtBUDGET_YEAR.Text = strTemp
      ElseIf index = 2 Then
      If Not Validate_Date(mskDate(index).Text, , , , False) Then
         GoTo BEFORE_EXIT
   Else
      For i = MSKDATE_INDEX_ACCNAME To MSKDATE_INDEX_HEADOFF_NAME
         Select Case i
            Case MSKDATE_INDEX_ACCNAME
               If cboAccName.Text = "" Then GoTo NEXT_I
            Case MSKDATE_INDEX_APPR_NAME
               If cboApprName.Text = "" Then GoTo NEXT_I
            Case MSKDATE_INDEX_AUDIT_NAME
               If cboAuditName.Text = "" Then GoTo NEXT_I
            Case MSKDATE_INDEX_HEADOFF_NAME
               If cboHeadOffName.Text = "" Then GoTo NEXT_I
            Case MSKDATE_INDEX_HEADSTORE_NAME
               If cboHeadStoreName.Text = "" Then GoTo NEXT_I
            Case MSKDATE_INDEX_SENDER_NAME
               If cboSenderName.Text = "" Then GoTo NEXT_I
            Case MSKDATE_INDEX_STORE_NAME
               If cboStoreName.Text = "" Then GoTo NEXT_I
          End Select

          If mskDate(i).Text = gConstMskDate Then
             mskDate(i).Text = mskDate(index).Text
          End If
NEXT_I:
         Next i
      End If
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

Private Function GetPeriod_FromDate(pData As String) As String
On Error GoTo ErrHandle
Dim lngTemp As Long

   If Trim$(pData) = "" Then
      GetPeriod_FromDate = ""
      GoTo BEFORE_EXIT
   End If
   
'''   lngTemp = GetPeriod(pData)
'''
'''   If gCurrBudgetEquipType = gBudgetType.Gov_Code Then
'''      If lngTemp > 12 Then
'''         GetPeriod_FromDate = "24"
'''         GoTo BEFORE_EXIT
'''      Else
'''         GetPeriod_FromDate = "12"
'''         GoTo BEFORE_EXIT
'''      End If
'''   ElseIf gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
'''      If lngTemp > 12 Then
'''         GetPeriod_FromDate = "24"
'''         GoTo BEFORE_EXIT
'''      Else
'''         GetPeriod_FromDate = "12"
'''         GoTo BEFORE_EXIT
'''      End If
'''   End If
   
   '07/12/2004
   GetPeriod_FromDate = GetPeriod(pData)
   '07/12/2004
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPeriod_FromDate")
   Err.Raise gErrhandler.LastErrNo, "GetPeriod", gErrhandler.LastErrMsg
End Function


Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_OrgAddress(txt.Text, False)
   aData(0) = mID(sDataOrg, 1, 3)
   aData(1) = mID(sDataOrg, 4, 2)
   
   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, lngSin, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   
'   lngSout = gSASc.CallService("E1_GetOrg", lngSin, CALL_SERVICE_TIMEOUT)
'   If lngSout <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_GetOrg", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, lngSout, , , , txtMsgDetail) Then GoTo BEFORE_EXIT
   
   mOrgID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function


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

Private Sub txtBrandCode_Change()
On Error GoTo ErrHandle
   If mOldBrandCode <> txtBrandCode.Text Then
      mOldBrandCode = txtBrandCode.Text
      txtBrandName.Text = ""
      txtProdNo.Text = ""
      txtProdNo.tag = ""
      txtProdName.Text = ""
      txtUnitCount.Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrandCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrandCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtBrandCode.Text)) = 0 Then
         Call MsgBox(GetMsg(Missing_Data, lblBrand.Caption))
         txtBrandCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not E6_GetMake Then
         GoTo BEFORE_EXIT
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBrandCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtProdNo_Change()
On Error GoTo ErrHandle
   If mOldProdCode <> txtProdNo.Text Then
      mOldProdCode = txtProdNo.Text
      txtProdNo.tag = ""
      txtProdName.Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtProdNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtProdNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If KeyAscii = vbKeyReturn Then
      If Trim$(txtBrandName.Text) = "" Then
         MsgBox "กรุณากรอกข้อมูลยี่ห้อก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
         txtProdNo.Text = ""
         txtProdNo.tag = ""
         txtProdName.Text = ""
         mLock.UnlockUI
         txtBrandCode.SetFocus
         GoTo BEFORE_EXIT
      Else
         Call E6_GetPart
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtProdNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtQuantity_LostFocus()
On Error GoTo ErrHandle
Dim strTemp As String

   If Trim$(txtQuantity.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtQuantity.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtQuantity.Enabled = True
      txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTemp = Trim$(txtQuantity.Text)
   strTemp = Format_Number(strTemp, 0, True)
   If Len(strTemp) > 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", " [ตัวเลขทศนิยม 6 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtQuantity.Enabled = True
      txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtQuantity.Text = Format_Number(txtQuantity.Text, 0, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTranNo_Change()
On Error GoTo ErrHandle

   If ((mSubMode = Ready Or mSubMode = Initial) And mBuftxttranno <> "") Then
      mBuftxttranno = ""
      mOld_Doc_no = ""
      Call ClearField("txtTranNo")
      Call ClearSubField
      'Call Clear_m703
      mSubMode = Initial
      Call SetMode(Me, Initial)
      Call SetButton(Initial)
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTranNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTranNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If (mSubMode <> Add) And (mSubMode <> Edit) Then
         If KeyCode = vbKeyReturn Then
         
            If Not CheckKeyPress_Permission(cmdSearch.tag, KeyCode) Then
               GoTo BEFORE_EXIT
            End If
         
            If Len(txtTranNo.Text) = 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblTranNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               txtTranNo.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If Trim$(mOld_Doc_no) <> Trim$(txtTranNo.Text) Then
               Call SearchOrgTran
            End If
               
            mBuftxttranno = Trim$(txtTranNo.Text)
         End If
   End If
         
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTranNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetDate(CboSel As ComboSelect, index As Integer)
On Error GoTo ErrHandle

   If CboSel.Text = "" Then
      mskDate(index).Text = gConstMskDate
   Else
      If mskDate(index).Text <> gConstMskDate Then
         GoTo BEFORE_EXIT
      Else
         If Not Validate_Date(mskDate(MSKDATE_INDEX_AUDIT_NAME).Text, , , , False) Then GoTo BEFORE_EXIT
         mskDate(index).Text = mskDate(MSKDATE_INDEX_AUDIT_NAME).Text
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMskDate")
   Err.Raise gErrhandler.LastErrNo, "SetMskDate", gErrhandler.LastErrMsg
End Sub

Private Sub cboAuditName_Click()
On Error GoTo ErrHandle
   
   txtAuditPosition.Text = cboAuditName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAuditName_Change()
On Error GoTo ErrHandle

   txtAuditPosition.Text = cboAuditName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAccName_Click()
On Error GoTo ErrHandle

   txtAccPosition.Text = cboAccName.Text2
      
   Call SetDate(cboAccName, MSKDATE_INDEX_ACCNAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAccName_Change()
On Error GoTo ErrHandle

   txtAccPosition.Text = cboAccName.Text2

   Call SetDate(cboAccName, MSKDATE_INDEX_ACCNAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSenderName_Click()
On Error GoTo ErrHandle

   txtSenderPosition.Text = cboSenderName.Text2
     
   Call SetDate(cboSenderName, MSKDATE_INDEX_SENDER_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSenderName_Change()
On Error GoTo ErrHandle

   txtSenderPosition.Text = cboSenderName.Text2
         
   Call SetDate(cboSenderName, MSKDATE_INDEX_SENDER_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Click()
On Error GoTo ErrHandle

   txtApprPosition.Text = cboApprName.Text2
      
   Call SetDate(cboApprName, MSKDATE_INDEX_APPR_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Change()
On Error GoTo ErrHandle

   txtApprPosition.Text = cboApprName.Text2
         
   Call SetDate(cboApprName, MSKDATE_INDEX_APPR_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadOffName_Click()
On Error GoTo ErrHandle

   txtHeadOffPosition.Text = cboHeadOffName.Text2
         
   Call SetDate(cboHeadOffName, MSKDATE_INDEX_HEADOFF_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadOffName_Change()
On Error GoTo ErrHandle

   txtHeadOffPosition.Text = cboHeadOffName.Text2
         
   Call SetDate(cboHeadOffName, MSKDATE_INDEX_HEADOFF_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStoreName_Click()
On Error GoTo ErrHandle

   txtStorePosition.Text = cboStoreName.Text2
      
   Call SetDate(cboStoreName, MSKDATE_INDEX_STORE_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStoreName_Change()
On Error GoTo ErrHandle

   txtStorePosition.Text = cboStoreName.Text2
      
   Call SetDate(cboStoreName, MSKDATE_INDEX_STORE_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadstoreName_Click()
On Error GoTo ErrHandle

   txtHeadStorePosition.Text = cboHeadStoreName.Text2
      
   Call SetDate(cboHeadStoreName, MSKDATE_INDEX_HEADSTORE_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadstoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadstoreName_Change()
On Error GoTo ErrHandle

   txtHeadStorePosition.Text = cboHeadStoreName.Text2
         
   Call SetDate(cboHeadStoreName, MSKDATE_INDEX_HEADSTORE_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadstoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ApproveTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   ApproveTransOrg = False
   
   strServiceName = "E7_ApproveTransOrg"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mData(CH_FROM_ORG_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg, False)

   If lngRetCode = RET_STOCK_NOT_ENOUGH Then
      Dim Frm As frmEMSS752
      Set Frm = New frmEMSS752
      
      Load Frm
      Call Frm.Init(lngSout)
      Frm.show vbModal
      
      Set Frm = Nothing
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   ApproveTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveTransOrg")
   Err.Raise gErrhandler.LastErrNo, "ApproveTransOrg", gErrhandler.LastErrMsg
End Function

Private Function CancelTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   CancelTransOrg = False
   
   strServiceName = "E7_CancelTransOrg"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mData(CH_FROM_ORG_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg, False)

   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   CancelTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelTransOrg")
   Err.Raise gErrhandler.LastErrNo, "CancelTransOrg", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle

   Select Case Status
      Case CONST_TRANS_DOC_STATUS_OPEN
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_OPEN
      Case CONST_TRANS_DOC_STATUS_NO
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_NO
      Case CONST_TRANS_DOC_STATUS_YES
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_YES
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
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
