VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB11 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   21000
   ClientLeft      =   60
   ClientTop       =   0
   ClientWidth     =   11805
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   21004.91
   ScaleMode       =   0  'User
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraName 
      BackColor       =   &H00E8EFE0&
      Height          =   3749
      Left            =   60
      TabIndex        =   30
      Top             =   17220
      Width           =   11415
      Begin VB.CommandButton cmdApproveDate 
         Height          =   300
         Left            =   3170
         Style           =   1  'Graphical
         TabIndex        =   184
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin EMS.SmartTextBox txtBuyerPos 
         Height          =   315
         Left            =   2160
         TabIndex        =   31
         Top             =   1920
         Width           =   3255
         _ExtentX        =   5741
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
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtCreatePos 
         Height          =   315
         Left            =   7320
         TabIndex        =   32
         Top             =   660
         Width           =   3255
         _ExtentX        =   5741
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
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtApprovePos 
         Height          =   315
         Left            =   2160
         TabIndex        =   33
         Top             =   660
         Width           =   3255
         _ExtentX        =   5741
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
         FixLength       =   -1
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
      Begin EMS.ComboSelect cboApproveName 
         Height          =   315
         Left            =   2160
         TabIndex        =   34
         Top             =   300
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         LockLevel       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "คณะกรรมการตรวจรับ คนที่ 1"
      End
      Begin EMS.ComboSelect cboCreateName 
         Height          =   315
         Left            =   7320
         TabIndex        =   35
         Top             =   300
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         LockLevel       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "คณะกรรมการตรวจรับ คนที่ 2"
      End
      Begin EMS.ComboSelect cboBuyerName 
         Height          =   315
         Left            =   2160
         TabIndex        =   36
         Top             =   1560
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         LockLevel       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "คณะกรรมการตรวจรับ คนที่ 3"
      End
      Begin EMS.SmartTextBox txtAttVenderPos 
         Height          =   315
         Left            =   7320
         TabIndex        =   44
         Top             =   2820
         Width           =   3255
         _ExtentX        =   5741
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
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtAttestorBuyerPos 
         Height          =   315
         Left            =   2160
         TabIndex        =   45
         Top             =   2820
         Width           =   3255
         _ExtentX        =   5741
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
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtVenderPos 
         Height          =   315
         Left            =   7320
         TabIndex        =   46
         Top             =   1920
         Width           =   3255
         _ExtentX        =   5741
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
         FixLength       =   -1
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
      Begin EMS.ComboSelect cboAttVenderName 
         Height          =   315
         Left            =   7320
         TabIndex        =   47
         Top             =   2460
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         LockLevel       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "คณะกรรมการประเมินราคากลาง คนที่ 3"
      End
      Begin EMS.ComboSelect cboAttestorBuyerName 
         Height          =   315
         Left            =   2160
         TabIndex        =   48
         Top             =   2460
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         LockLevel       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "คณะกรรมการประเมินราคากลาง คนที่ 2"
      End
      Begin EMS.ComboSelect cboVenderName 
         Height          =   315
         Left            =   7320
         TabIndex        =   49
         Top             =   1560
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         LockLevel       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "คณะกรรมการประเมินราคากลาง คนที่ 1"
      End
      Begin MSMask.MaskEdBox mskApproveDate 
         Height          =   300
         Left            =   2160
         TabIndex        =   185
         Top             =   1020
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblApproveDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อนุมัติวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1320
         TabIndex        =   186
         Top             =   1020
         Width           =   735
      End
      Begin VB.Label lblVenderName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ขาย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6840
         TabIndex        =   55
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label lblAttestorBuyerName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พยาน (คนที่ 1)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   54
         Top             =   2460
         Width           =   1005
      End
      Begin VB.Label lblAttVenderName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พยาน (คนที่ 2)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6195
         TabIndex        =   53
         Top             =   2460
         Width           =   1020
      End
      Begin VB.Label lblVenderPos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6600
         TabIndex        =   52
         Top             =   1920
         Width           =   615
      End
      Begin VB.Label lblAttestorBuyerPos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1440
         TabIndex        =   51
         Top             =   2820
         Width           =   615
      End
      Begin VB.Label lblAttVenderPos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6600
         TabIndex        =   50
         Top             =   2820
         Width           =   615
      End
      Begin VB.Label lblBuyerPos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1440
         TabIndex        =   42
         Top             =   1920
         Width           =   615
      End
      Begin VB.Label lblCreatePos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6600
         TabIndex        =   41
         Top             =   660
         Width           =   615
      End
      Begin VB.Label lblApprovePos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1455
         TabIndex        =   40
         Top             =   660
         Width           =   600
      End
      Begin VB.Label lblBuyerName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ซื้อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1755
         TabIndex        =   39
         Top             =   1560
         Width           =   300
      End
      Begin VB.Label lblCreateName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6735
         TabIndex        =   38
         Top             =   300
         Width           =   480
      End
      Begin VB.Label lblApproveName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้มีอำนาจอนุมัติ รับราคา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   390
         TabIndex        =   37
         Top             =   300
         Width           =   1665
      End
   End
   Begin VB.Frame fraPay 
      BackColor       =   &H00FFF0E1&
      Height          =   3749
      Left            =   60
      TabIndex        =   143
      Top             =   14220
      Width           =   11415
      Begin VB.Frame fraPayPeriod 
         BackColor       =   &H00FFF0E1&
         Caption         =   "รายละเอียดงวดการชำระ"
         Height          =   2940
         Left            =   120
         TabIndex        =   172
         Top             =   660
         Width           =   11175
         Begin VB.CommandButton cmdDeleteDtl 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9720
            TabIndex        =   175
            Top             =   2430
            Width           =   1335
         End
         Begin VB.CommandButton cmdEditDtl 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9720
            TabIndex        =   173
            Top             =   2025
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancelDtl 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9720
            TabIndex        =   188
            Top             =   2430
            Width           =   1335
         End
         Begin VB.CommandButton cmdAddDtl 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9720
            TabIndex        =   174
            Top             =   1620
            Width           =   1335
         End
         Begin VB.CommandButton cmdConfirmDtl 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   9720
            TabIndex        =   187
            Top             =   2025
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtPeriodNo 
            Height          =   315
            Left            =   2370
            TabIndex        =   176
            TabStop         =   0   'False
            Top             =   1620
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtPeriodAmt 
            Height          =   315
            Left            =   2370
            TabIndex        =   177
            Top             =   1980
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtMinusInsurAmt 
            Height          =   315
            Left            =   6840
            TabIndex        =   178
            TabStop         =   0   'False
            Top             =   1620
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtTotalPeriodAmt 
            Height          =   315
            Left            =   6840
            TabIndex        =   179
            TabStop         =   0   'False
            Top             =   1980
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin GridEX20.GridEX grdPay 
            Height          =   1305
            Left            =   90
            TabIndex        =   218
            Top             =   240
            Width           =   10965
            _ExtentX        =   19341
            _ExtentY        =   2302
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSB11.frx":0000
            FormatStyle(2)  =   "frmEMSSB11.frx":015C
            FormatStyle(3)  =   "frmEMSSB11.frx":020C
            FormatStyle(4)  =   "frmEMSSB11.frx":02C0
            FormatStyle(5)  =   "frmEMSSB11.frx":0398
            FormatStyle(6)  =   "frmEMSSB11.frx":0450
            FormatStyle(7)  =   "frmEMSSB11.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB11.frx":0550
         End
         Begin VB.Label lblPeriodNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งวดที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1920
            TabIndex        =   183
            Top             =   1680
            Width           =   375
         End
         Begin VB.Label lblPeriodAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ต้องจ่ายตามงวด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   330
            TabIndex        =   182
            Top             =   2040
            Width           =   1965
         End
         Begin VB.Label lblMinusInsurAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หักเงินประกันผลงานเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4755
            TabIndex        =   181
            Top             =   1680
            Width           =   2010
         End
         Begin VB.Label lblTotalPeriodAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ต้องจ่ายสุทธิ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5070
            TabIndex        =   180
            Top             =   2040
            Width           =   1695
         End
      End
      Begin VB.OptionButton optPayTypePeriod 
         BackColor       =   &H00FFF0E1&
         Caption         =   "แบ่งชำระเป็นงวด"
         Height          =   195
         Left            =   2640
         TabIndex        =   145
         Top             =   300
         Width           =   1575
      End
      Begin VB.OptionButton optPayTypeFull 
         BackColor       =   &H00FFF0E1&
         Caption         =   "จ่ายครั้งเดียวเต็มจำนวน"
         Height          =   195
         Left            =   280
         TabIndex        =   144
         Top             =   300
         Width           =   2055
      End
      Begin EMS.SmartTextBox txtInsurPercent 
         Height          =   315
         Left            =   6290
         TabIndex        =   147
         Top             =   300
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtInsurAmt 
         Height          =   315
         Left            =   8520
         TabIndex        =   148
         TabStop         =   0   'False
         Top             =   300
         Width           =   2145
         _ExtentX        =   3784
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   3
         MaxValue        =   9999999
         MaxLength       =   30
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
      Begin VB.Frame fraPayFull 
         BackColor       =   &H00FFF0E1&
         Caption         =   "ผู้ซื้อตกลงชำระเงินค่าสิ่งของแก่ผู้ขาย ดังนี้"
         Height          =   2625
         Left            =   120
         TabIndex        =   151
         Top             =   660
         Width           =   11175
         Begin MSMask.MaskEdBox mskCashBbNo 
            Height          =   315
            Left            =   7365
            TabIndex        =   225
            Top             =   1560
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin VB.ComboBox cboCashBankName 
            Height          =   315
            Left            =   1920
            TabIndex        =   222
            Top             =   1200
            Width           =   2800
         End
         Begin VB.OptionButton optPayTypeT 
            BackColor       =   &H00FFF0E1&
            Caption         =   $"frmEMSSB11.frx":0728
            Height          =   405
            Left            =   450
            TabIndex        =   153
            Top             =   1140
            Width           =   1455
         End
         Begin VB.OptionButton optPayTypeO 
            BackColor       =   &H00FFF0E1&
            Caption         =   "อื่นๆ"
            Height          =   255
            Left            =   450
            TabIndex        =   154
            Top             =   2100
            Width           =   615
         End
         Begin VB.OptionButton optPayTypeA 
            BackColor       =   &H00FFF0E1&
            Caption         =   "เงินล่วงหน้า"
            Height          =   255
            Left            =   450
            TabIndex        =   152
            Top             =   300
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtAdvancePercent 
            Height          =   315
            Left            =   1920
            TabIndex        =   155
            Top             =   300
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtAdvanceAmt 
            Height          =   315
            Left            =   3870
            TabIndex        =   158
            TabStop         =   0   'False
            Top             =   300
            Width           =   2145
            _ExtentX        =   3784
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtAdvancePeriod 
            Height          =   315
            Left            =   1920
            TabIndex        =   161
            Top             =   660
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   1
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
         Begin EMS.SmartTextBox txtRemainAdvance 
            Height          =   315
            Left            =   3870
            TabIndex        =   164
            TabStop         =   0   'False
            Top             =   660
            Width           =   2145
            _ExtentX        =   3784
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtBranchName 
            Height          =   315
            Left            =   5265
            TabIndex        =   167
            Top             =   1200
            Width           =   3300
            _ExtentX        =   5821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtCashBbName 
            Height          =   315
            Left            =   1920
            TabIndex        =   169
            Top             =   1560
            Width           =   4000
            _ExtentX        =   7064
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtOtherDesc 
            Height          =   315
            Left            =   1920
            TabIndex        =   171
            Top             =   2100
            Width           =   7310
            _ExtentX        =   12885
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin VB.Label lblCashBbName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   168
            Top             =   1560
            Width           =   540
         End
         Begin VB.Label lblCashBbNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6570
            TabIndex        =   170
            Top             =   1560
            Width           =   705
         End
         Begin VB.Label lblBranchName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4875
            TabIndex        =   166
            Top             =   1200
            Width           =   330
         End
         Begin VB.Label lblBathAdv 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท จะจ่ายให้เมื่อได้รับสิ่งของครบตามสัญญา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6120
            TabIndex        =   165
            Top             =   660
            Width           =   3060
         End
         Begin VB.Label lblRemainAdv 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เงินที่เหลือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3075
            TabIndex        =   163
            Top             =   660
            Width           =   735
         End
         Begin VB.Label lblDay 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2610
            TabIndex        =   162
            Top             =   660
            Width           =   210
         End
         Begin VB.Label lblAdvancePeriod 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จ่ายให้ภายใน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   750
            TabIndex        =   160
            Top             =   660
            Width           =   960
         End
         Begin VB.Label lblBath7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6120
            TabIndex        =   159
            Top             =   300
            Width           =   285
         End
         Begin VB.Label lblAdvanceAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3240
            TabIndex        =   157
            Top             =   300
            Width           =   570
         End
         Begin VB.Label lblPercent 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2610
            TabIndex        =   156
            Top             =   300
            Width           =   120
         End
      End
      Begin VB.Label lblBath6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10800
         TabIndex        =   150
         Top             =   300
         Width           =   285
      End
      Begin VB.Label lblInsurAmt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็นเงินทั้งสิ้น"
         Height          =   195
         Left            =   7440
         TabIndex        =   149
         Top             =   300
         Width           =   1035
      End
      Begin VB.Label lblInsurPercent 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เงินประกันผลงานร้อยละ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4560
         TabIndex        =   146
         Top             =   300
         Width           =   1680
      End
   End
   Begin VB.Frame fraBail 
      BackColor       =   &H00E8EFE0&
      Height          =   3749
      Left            =   60
      TabIndex        =   111
      Top             =   10440
      Width           =   11415
      Begin MSMask.MaskEdBox mskBailBbNo 
         Height          =   315
         Left            =   7440
         TabIndex        =   224
         Top             =   1900
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin VB.ComboBox cboBankName 
         Height          =   315
         Left            =   2000
         TabIndex        =   223
         Top             =   1150
         Width           =   2800
      End
      Begin VB.ComboBox cboBailBankName 
         Height          =   315
         ItemData        =   "frmEMSSB11.frx":074B
         Left            =   2000
         List            =   "frmEMSSB11.frx":074D
         TabIndex        =   221
         Top             =   1550
         Width           =   2800
      End
      Begin VB.OptionButton optBailTypeO 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อื่นๆ"
         Height          =   195
         Left            =   480
         TabIndex        =   129
         Top             =   2300
         Width           =   615
      End
      Begin VB.CommandButton cmdBailBbDate 
         Height          =   300
         Left            =   10740
         Style           =   1  'Graphical
         TabIndex        =   125
         TabStop         =   0   'False
         Top             =   1900
         Width           =   375
      End
      Begin VB.CommandButton cmdChequeDate 
         Height          =   300
         Left            =   10740
         Style           =   1  'Graphical
         TabIndex        =   122
         TabStop         =   0   'False
         Top             =   1150
         Width           =   375
      End
      Begin VB.OptionButton optBailTypeB 
         BackColor       =   &H00E8EFE0&
         Caption         =   $"frmEMSSB11.frx":074F
         Height          =   465
         Left            =   480
         TabIndex        =   120
         Top             =   1490
         Width           =   1455
      End
      Begin VB.OptionButton optBailTypeT 
         BackColor       =   &H00E8EFE0&
         Caption         =   "เช็คธนาคาร"
         Height          =   195
         Left            =   480
         TabIndex        =   119
         Top             =   1150
         Width           =   1215
      End
      Begin VB.OptionButton optBailTypeC 
         BackColor       =   &H00E8EFE0&
         Caption         =   "เงินสด"
         Height          =   195
         Left            =   480
         TabIndex        =   118
         Top             =   750
         Width           =   855
      End
      Begin EMS.SmartTextBox txtBailAmt 
         Height          =   315
         Left            =   2000
         TabIndex        =   113
         TabStop         =   0   'False
         Top             =   300
         Width           =   2000
         _ExtentX        =   3519
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtBailPercent 
         Height          =   315
         Left            =   5700
         TabIndex        =   115
         Top             =   300
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin MSMask.MaskEdBox mskChequeDate 
         Height          =   315
         Left            =   9735
         TabIndex        =   123
         Top             =   1150
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskBailBbDate 
         Height          =   315
         Left            =   9735
         TabIndex        =   126
         Top             =   1900
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtCashDesc 
         Height          =   315
         Left            =   1995
         TabIndex        =   128
         Top             =   750
         Width           =   9120
         _ExtentX        =   16087
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtBailOtherDesc 
         Height          =   315
         Left            =   1995
         TabIndex        =   131
         Top             =   2300
         Width           =   9120
         _ExtentX        =   16087
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtFinePercent 
         Height          =   315
         Left            =   1995
         TabIndex        =   132
         Top             =   3100
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtBailBbName 
         Height          =   315
         Left            =   1995
         TabIndex        =   135
         Top             =   1900
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtChequeNo 
         Height          =   315
         Left            =   5340
         TabIndex        =   137
         Top             =   1150
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtChequeAmt 
         Height          =   315
         Left            =   7395
         TabIndex        =   139
         TabStop         =   0   'False
         Top             =   1150
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtBailBbBranch 
         Height          =   315
         Left            =   5340
         TabIndex        =   141
         Top             =   1550
         Width           =   3300
         _ExtentX        =   5821
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtFinePerday 
         Height          =   315
         Left            =   1995
         TabIndex        =   227
         Top             =   2700
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtFineDesc 
         Height          =   315
         Left            =   5805
         TabIndex        =   229
         Top             =   2700
         Width           =   5310
         _ExtentX        =   9366
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblFineDesc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รายละเอียดค่าปรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4425
         TabIndex        =   230
         Top             =   2700
         Width           =   1290
      End
      Begin VB.Label lblFineBath 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3600
         TabIndex        =   228
         Top             =   2700
         Width           =   285
      End
      Begin VB.Label lblFinePerday 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าปรับผิดสัญญาวันละ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   375
         TabIndex        =   226
         Top             =   2700
         Width           =   1500
      End
      Begin VB.Label lblBailBbNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บัญชี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6690
         TabIndex        =   142
         Top             =   1900
         Width           =   705
      End
      Begin VB.Label lblBailBbBranch 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สาขา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4935
         TabIndex        =   140
         Top             =   1550
         Width           =   330
      End
      Begin VB.Label lblChequeAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6585
         TabIndex        =   138
         Top             =   1150
         Width           =   765
      End
      Begin VB.Label lblChequeNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4920
         TabIndex        =   136
         Top             =   1150
         Width           =   360
      End
      Begin VB.Label lblBath8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4080
         TabIndex        =   134
         Top             =   300
         Width           =   285
      End
      Begin VB.Label lblFinePercent2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "% ต่อวัน ของราคาสิ่งของที่ยังไม่ได้รับมอบ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2910
         TabIndex        =   133
         Top             =   3100
         Width           =   2805
      End
      Begin VB.Label lblFinePercent 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าปรับผิดสัญญา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   130
         Top             =   3100
         Width           =   1125
      End
      Begin VB.Label lblBailBbDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9180
         TabIndex        =   127
         Top             =   1900
         Width           =   480
      End
      Begin VB.Label lblChequeDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9345
         TabIndex        =   124
         Top             =   1150
         Width           =   315
      End
      Begin VB.Label lblBailBbName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อบัญชี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   121
         Top             =   1900
         Width           =   540
      End
      Begin VB.Label lblType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "โดย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   117
         Top             =   750
         Width           =   285
      End
      Begin VB.Label lblBailPercent2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ของราคาทั้งหมดตามสัญญา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6645
         TabIndex        =   116
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label lblBailPercent 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "คิดเป็นร้อยละ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4680
         TabIndex        =   114
         Top             =   300
         Width           =   960
      End
      Begin VB.Label lblBailAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เงินประกันสัญญา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   112
         Top             =   300
         Width           =   1200
      End
   End
   Begin VB.Frame fraReserve 
      BackColor       =   &H00FFF0E1&
      Height          =   3749
      Left            =   60
      TabIndex        =   74
      Top             =   7110
      Width           =   11415
      Begin VB.Frame fraReserveCompound 
         BackColor       =   &H00FFF0E1&
         Caption         =   "การผูกพันงบประมาณข้ามปี"
         Height          =   1170
         Left            =   120
         TabIndex        =   97
         Top             =   2160
         Width           =   11175
         Begin VB.CommandButton cmdApprCompoundDate 
            Height          =   300
            Left            =   7620
            Style           =   1  'Graphical
            TabIndex        =   103
            TabStop         =   0   'False
            Top             =   555
            Width           =   375
         End
         Begin VB.CheckBox chkCompoundFlag 
            BackColor       =   &H00FFF0E1&
            Caption         =   "อนุมัติให้ผูกพันงบประมาณข้ามปี"
            Height          =   255
            Left            =   900
            TabIndex        =   98
            Top             =   240
            Width           =   2505
         End
         Begin EMS.SmartTextBox txtCompoundYearFr 
            Height          =   315
            Left            =   900
            TabIndex        =   100
            Top             =   555
            Width           =   800
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtApprCompoundNo 
            Height          =   315
            Left            =   3930
            TabIndex        =   102
            Top             =   555
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin MSMask.MaskEdBox mskApprCompoundDate 
            Height          =   300
            Left            =   6615
            TabIndex        =   104
            Top             =   555
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprCompoundAmt 
            Height          =   315
            Left            =   8625
            TabIndex        =   107
            Top             =   555
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtCompoundYearTo 
            Height          =   315
            Left            =   2520
            TabIndex        =   110
            Top             =   555
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin VB.Label lblCompoundYearTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงปี พ.ศ."
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1770
            TabIndex        =   109
            Top             =   555
            Width           =   660
         End
         Begin VB.Label lblBath5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10680
            TabIndex        =   108
            Top             =   555
            Width           =   285
         End
         Begin VB.Label lblApprCompoundAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วงเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8130
            TabIndex        =   106
            Top             =   555
            Width           =   435
         End
         Begin VB.Label lblApprCompoundDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6060
            TabIndex        =   105
            Top             =   555
            Width           =   480
         End
         Begin VB.Label lblApprCompoundNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3480
            TabIndex        =   101
            Top             =   555
            Width           =   360
         End
         Begin VB.Label lblCompoundYearFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จากปี พ.ศ."
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   60
            TabIndex        =   99
            Top             =   555
            Width           =   750
         End
      End
      Begin VB.CommandButton cmdAllocateDocDate 
         Height          =   300
         Left            =   6645
         Style           =   1  'Graphical
         TabIndex        =   92
         TabStop         =   0   'False
         Top             =   1740
         Width           =   375
      End
      Begin VB.CommandButton cmdAppMoneyDate 
         Height          =   300
         Left            =   6645
         Style           =   1  'Graphical
         TabIndex        =   87
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin EMS.SmartTextBox txtExpBudgetYear 
         Height          =   315
         Left            =   2340
         TabIndex        =   76
         Top             =   300
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtHighwayNo 
         Height          =   315
         Left            =   2340
         TabIndex        =   78
         Top             =   660
         Width           =   8600
         _ExtentX        =   15161
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtHighwayName 
         Height          =   315
         Left            =   2340
         TabIndex        =   80
         Top             =   1020
         Width           =   4680
         _ExtentX        =   8255
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtHighwayAmt 
         Height          =   315
         Left            =   8760
         TabIndex        =   82
         Top             =   1020
         Width           =   2160
         _ExtentX        =   3810
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtAppMoneyAmt 
         Height          =   315
         Left            =   8760
         TabIndex        =   84
         Top             =   1380
         Width           =   2160
         _ExtentX        =   3810
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtAppMoneyNo 
         Height          =   315
         Left            =   2340
         TabIndex        =   86
         Top             =   1380
         Width           =   2610
         _ExtentX        =   4604
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin MSMask.MaskEdBox mskAppMoneyDate 
         Height          =   300
         Left            =   5640
         TabIndex        =   88
         Top             =   1380
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtAllocateDocNo 
         Height          =   315
         Left            =   2340
         TabIndex        =   91
         Top             =   1740
         Width           =   2610
         _ExtentX        =   4604
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin MSMask.MaskEdBox mskAllocateDocDate 
         Height          =   300
         Left            =   5640
         TabIndex        =   93
         Top             =   1740
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblBath4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   11000
         TabIndex        =   96
         Top             =   1380
         Width           =   285
      End
      Begin VB.Label lblBath3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   11000
         TabIndex        =   95
         Top             =   1020
         Width           =   285
      End
      Begin VB.Label lblAllocateDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5085
         TabIndex        =   94
         Top             =   1740
         Width           =   480
      End
      Begin VB.Label lblAllocateDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เงินจัดสรรตามหนังสือเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   405
         TabIndex        =   90
         Top             =   1740
         Width           =   1860
      End
      Begin VB.Label lblAppMoneyDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5085
         TabIndex        =   89
         Top             =   1380
         Width           =   480
      End
      Begin VB.Label lblAppMoneyNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับอนุมัติเงินประจำงวดเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   85
         Top             =   1380
         Width           =   2145
      End
      Begin VB.Label lblAppMoneyAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็นเงินทั้งสิ้น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7740
         TabIndex        =   83
         Top             =   1380
         Width           =   960
      End
      Begin VB.Label lblHighwayAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8205
         TabIndex        =   81
         Top             =   1020
         Width           =   495
      End
      Begin VB.Label lblHighwayName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อสายทางหรือตอน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   960
         TabIndex        =   79
         Top             =   1020
         Width           =   1320
      End
      Begin VB.Label lblHighwayNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ทางหลวงหมายเลข"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1005
         TabIndex        =   77
         Top             =   660
         Width           =   1260
      End
      Begin VB.Label lblExpBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   $"frmEMSSB11.frx":076E
         ForeColor       =   &H00FF0000&
         Height          =   390
         Left            =   420
         TabIndex        =   75
         Top             =   240
         Width           =   1860
      End
   End
   Begin EMS_Control.SmartTab tabMenu 
      Height          =   315
      Left            =   150
      TabIndex        =   43
      Top             =   2115
      Width           =   2835
      _ExtentX        =   5001
      _ExtentY        =   556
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
   Begin VB.Frame fraOrder 
      BackColor       =   &H00BCF9FE&
      Height          =   3749
      Left            =   150
      TabIndex        =   189
      Top             =   2430
      WhatsThisHelpID =   120
      Width           =   11415
      Begin VB.Frame fraAsset 
         BackColor       =   &H00BCF9FE&
         BorderStyle     =   0  'None
         Height          =   1125
         Left            =   110
         TabIndex        =   231
         Top             =   2570
         Width           =   5550
         Begin EMS.SmartTextBox txtAssetOffEqName 
            Height          =   315
            Left            =   2325
            TabIndex        =   232
            TabStop         =   0   'False
            Top             =   390
            Width           =   3045
            _ExtentX        =   5371
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
            Left            =   1580
            TabIndex        =   233
            TabStop         =   0   'False
            Top             =   30
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
            Left            =   2330
            TabIndex        =   234
            TabStop         =   0   'False
            Top             =   30
            Width           =   3045
            _ExtentX        =   5371
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtOffEqProperty 
            Height          =   315
            Left            =   1580
            TabIndex        =   238
            Top             =   750
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtOffEqModel 
            Height          =   315
            Left            =   4070
            TabIndex        =   240
            Top             =   750
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtAssetOffEqCode 
            Height          =   315
            Left            =   1580
            TabIndex        =   241
            TabStop         =   0   'False
            Top             =   390
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
         Begin VB.Label lblOffEqModel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ/รุ่นแบบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3060
            TabIndex        =   239
            Top             =   750
            Width           =   915
         End
         Begin VB.Label lblOffEqProperty 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลักษณะ/คุณสมบัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   237
            Top             =   750
            Width           =   1245
         End
         Begin VB.Label lblAssetOffEqCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   80
            TabIndex        =   236
            Top             =   390
            Width           =   1395
         End
         Begin VB.Label lblOffEqTypeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสครุภัณฑ์สำนักงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   0
            TabIndex        =   235
            Top             =   30
            Width           =   1500
         End
      End
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   335
         Left            =   9900
         TabIndex        =   197
         Top             =   2955
         Width           =   1350
      End
      Begin VB.Frame fraEq 
         BackColor       =   &H00BCF9FE&
         BorderStyle     =   0  'None
         Height          =   1125
         Left            =   105
         TabIndex        =   190
         Top             =   2565
         Width           =   5550
         Begin VB.CommandButton cmdEqModelCode 
            Caption         =   "..."
            Height          =   315
            Left            =   2325
            TabIndex        =   210
            Top             =   750
            Width           =   375
         End
         Begin VB.CommandButton cmdEqMakeCode 
            Caption         =   "..."
            Height          =   315
            Left            =   2325
            TabIndex        =   209
            Top             =   390
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqMakeCode 
            Height          =   315
            Left            =   1580
            TabIndex        =   191
            Top             =   390
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtEqMakeName 
            Height          =   315
            Left            =   2715
            TabIndex        =   192
            TabStop         =   0   'False
            Top             =   390
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtEqModelCode 
            Height          =   315
            Left            =   1580
            TabIndex        =   193
            Top             =   750
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtEqModelName 
            Height          =   315
            Left            =   2715
            TabIndex        =   194
            TabStop         =   0   'False
            Top             =   750
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Left            =   1580
            TabIndex        =   212
            TabStop         =   0   'False
            Top             =   30
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Left            =   2330
            TabIndex        =   213
            TabStop         =   0   'False
            Top             =   30
            Width           =   3045
            _ExtentX        =   5371
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   50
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
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   214
            Top             =   30
            Width           =   1200
         End
         Begin VB.Label lblEqMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   285
            TabIndex        =   196
            Top             =   390
            Width           =   1215
         End
         Begin VB.Label lblEqModel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รุ่นเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   375
            TabIndex        =   195
            Top             =   750
            Width           =   1125
         End
      End
      Begin GridEX20.GridEX grdOrder 
         Height          =   1995
         Left            =   75
         TabIndex        =   198
         Top             =   165
         Width           =   11235
         _ExtentX        =   19817
         _ExtentY        =   3519
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSSB11.frx":07A0
         FormatStyle(2)  =   "frmEMSSB11.frx":08FC
         FormatStyle(3)  =   "frmEMSSB11.frx":09AC
         FormatStyle(4)  =   "frmEMSSB11.frx":0A60
         FormatStyle(5)  =   "frmEMSSB11.frx":0B38
         FormatStyle(6)  =   "frmEMSSB11.frx":0BF0
         FormatStyle(7)  =   "frmEMSSB11.frx":0CD0
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB11.frx":0CF0
      End
      Begin EMS.SmartTextBox txtTotalPrice 
         Height          =   315
         Left            =   8340
         TabIndex        =   199
         TabStop         =   0   'False
         Top             =   2955
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtOrderDetail 
         Height          =   315
         Left            =   1680
         TabIndex        =   200
         TabStop         =   0   'False
         Top             =   2230
         Width           =   3800
         _ExtentX        =   6694
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
         Left            =   6810
         TabIndex        =   201
         TabStop         =   0   'False
         Top             =   2600
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtUnitName 
         Height          =   315
         Left            =   8850
         TabIndex        =   202
         TabStop         =   0   'False
         Top             =   2595
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtPrice 
         Height          =   315
         Left            =   6810
         TabIndex        =   203
         Top             =   2950
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   18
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
      Begin EMS.SmartTextBox txtCountry 
         Height          =   315
         Left            =   6810
         TabIndex        =   204
         Top             =   3310
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblCountry 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเทศที่ผลิต"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   211
         Top             =   3310
         Width           =   975
      End
      Begin VB.Label lblOrderDetail 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รายการสิ่งของ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   650
         TabIndex        =   208
         Top             =   2230
         Width           =   960
      End
      Begin VB.Label lblQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6060
         TabIndex        =   207
         Top             =   2600
         Width           =   645
      End
      Begin VB.Label lblUnitName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8370
         TabIndex        =   206
         Top             =   2595
         Width           =   420
      End
      Begin VB.Label lblPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาหน่วยละ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5805
         TabIndex        =   205
         Top             =   2950
         Width           =   930
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3840
      TabIndex        =   9
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9210
      TabIndex        =   10
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2580
      TabIndex        =   8
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1320
      TabIndex        =   7
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   6
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10470
      TabIndex        =   11
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10470
      TabIndex        =   13
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5100
      TabIndex        =   29
      Top             =   6720
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FFFFFF&
      Height          =   6735
      Left            =   30
      TabIndex        =   14
      Top             =   -60
      Width           =   11655
      Begin VB.CommandButton cmdSupplier 
         Caption         =   "..."
         Height          =   315
         Left            =   2910
         TabIndex        =   219
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF101Date 
         Height          =   315
         Left            =   6090
         TabIndex        =   216
         TabStop         =   0   'False
         Top             =   1020
         Width           =   975
         _ExtentX        =   1720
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
      Begin EMS.ComboSelect cboConPeriodType 
         Height          =   315
         Left            =   9225
         TabIndex        =   215
         Top             =   1020
         Width           =   1785
         _ExtentX        =   3149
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
      Begin VB.CommandButton cmdFinConDate 
         Height          =   315
         Left            =   10605
         Style           =   1  'Graphical
         TabIndex        =   68
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin VB.CommandButton cmdF101 
         Caption         =   "..."
         Height          =   315
         Left            =   3945
         TabIndex        =   62
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdEndDate 
         Height          =   315
         Left            =   10605
         Style           =   1  'Graphical
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdStartDate 
         Height          =   315
         Left            =   7080
         Style           =   1  'Graphical
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdF109Date 
         Height          =   315
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdF109 
         Caption         =   "..."
         Height          =   315
         Left            =   3945
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF101 
         Height          =   315
         Left            =   1920
         TabIndex        =   4
         Top             =   1020
         Width           =   1995
         _ExtentX        =   3519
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
      Begin EMS.SmartTextBox txtTotalAmt 
         Height          =   315
         Left            =   1920
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtConPeriod 
         Height          =   315
         Left            =   8505
         TabIndex        =   3
         Top             =   1020
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtF109 
         Height          =   315
         Left            =   1920
         TabIndex        =   0
         Top             =   300
         Width           =   1995
         _ExtentX        =   3519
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
      Begin EMS.SmartTextBox txtUpdateDateTime 
         Height          =   315
         Left            =   9510
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   6405
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin EMS.SmartTextBox txtCreateDateTime 
         Height          =   315
         Left            =   3495
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   615
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin MSMask.MaskEdBox mskF109Date 
         Height          =   315
         Left            =   1920
         TabIndex        =   1
         Top             =   660
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskStartDate 
         Height          =   315
         Left            =   6090
         TabIndex        =   56
         Top             =   300
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskEndDate 
         Height          =   315
         Left            =   9600
         TabIndex        =   57
         Top             =   300
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtSupplierName 
         Height          =   315
         Left            =   3300
         TabIndex        =   64
         TabStop         =   0   'False
         Top             =   1380
         Width           =   5025
         _ExtentX        =   8864
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtConLoc 
         Height          =   315
         Left            =   6090
         TabIndex        =   65
         Top             =   660
         Width           =   4890
         _ExtentX        =   8625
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
      Begin MSMask.MaskEdBox mskFinConDate 
         Height          =   315
         Left            =   9600
         TabIndex        =   67
         Top             =   1380
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtTotalVatAmt 
         Height          =   315
         Left            =   6330
         TabIndex        =   71
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtSupplierCode 
         Height          =   315
         Left            =   1920
         TabIndex        =   220
         Top             =   1380
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblF101Date 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         Height          =   195
         Left            =   5520
         TabIndex        =   217
         Top             =   1020
         Width           =   495
      End
      Begin VB.Label lblTotalVatAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6195
         TabIndex        =   73
         Top             =   1710
         Width           =   45
      End
      Begin VB.Label lblBath2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8415
         TabIndex        =   72
         Top             =   1740
         Width           =   285
      End
      Begin VB.Label lblBath 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3975
         TabIndex        =   70
         Top             =   1740
         Width           =   285
      End
      Begin VB.Label lblFinConDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ภายในวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8655
         TabIndex        =   69
         Top             =   1380
         Width           =   855
      End
      Begin VB.Label lblConLoc 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานที่ส่งมอบ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5055
         TabIndex        =   66
         Top             =   660
         Width           =   960
      End
      Begin VB.Label lblSupplierName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   $"frmEMSSB11.frx":0EC8
         ForeColor       =   &H00FF0000&
         Height          =   390
         Left            =   600
         TabIndex        =   63
         Top             =   1320
         Width           =   1245
      End
      Begin VB.Label lblEndDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สิ้นสุดสัญญา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8355
         TabIndex        =   61
         Top             =   300
         Width           =   1155
      End
      Begin VB.Label lblStartDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เริ่มต้นสัญญา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4770
         TabIndex        =   60
         Top             =   300
         Width           =   1245
      End
      Begin VB.Label lblStatus 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   9150
         TabIndex        =   28
         Top             =   2160
         Width           =   2295
      End
      Begin VB.Label lblF109Date 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1260
         TabIndex        =   27
         Top             =   660
         Width           =   585
      End
      Begin VB.Label lblCreateUser 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   150
         TabIndex        =   26
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label lblCreateDateTime 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2775
         TabIndex        =   25
         Top             =   6300
         Width           =   735
      End
      Begin VB.Label lblUpdateDateTime 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8565
         TabIndex        =   24
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label lblUpdateUser 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5670
         TabIndex        =   23
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิง พ.1-01 เลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   480
         TabIndex        =   18
         Top             =   1020
         Width           =   1365
      End
      Begin VB.Label lblTotalAmt 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็นราคาทั้งสิ้น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   810
         TabIndex        =   17
         Top             =   1740
         Width           =   1035
      End
      Begin VB.Label lblConPeriod 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ก่อนวันส่งมอบ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7275
         TabIndex        =   16
         Top             =   1020
         Width           =   1155
      End
      Begin VB.Label lblF109 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขสัญญาที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   930
         TabIndex        =   15
         Top             =   300
         Width           =   915
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   11475
   End
End
Attribute VB_Name = "frmEMSSB11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB11"
Private Const FORM_TITLE = "บันทึกสัญญา"
Private Const SCREEN_ID = "EMSSB11"
Private mSCREEN_NO As String

Private Const TAB_1_ORDER As String = "รายการสิ่งของ"
Private Const TAB_2_RESERVE As String = "การเบิกจ่ายเงิน"
Private Const TAB_3_BAIL As String = "เงินประกัน"
Private Const TAB_4_PAY As String = "การชำระเงิน"
Private Const TAB_5_NAME As String = "ผู้ลงนาม/ผู้อนุมัติ"

Private Const LABEL_VAT_Y As String = "ซึ่งได้รวมภาษีมูลค่าเพิ่ม" & vbCrLf
Private Const LABEL_VAT_E As String = "ซึ่งยังไม่รวมภาษีมูลค่าเพิ่ม" & vbCrLf
Private Const LABEL_VAT_N As String = "ซึ่งไม่มีภาษีมูลค่าเพิ่ม"
Private Const LABEL_VAT As String = "ภาษีมูลค่าเพิ่ม" & vbCrLf & "จำนวน"

Private LABEL_VAT_TOP As Double

Private Const LABEL_DOC_STATUS As String = "สถานะ - "
Private Const LABEL_DOC_STATUS_Y As String = "ดำเนินการต่อแล้ว"
Private Const LABEL_DOC_STATUS_N As String = "ยังไม่ดำเนินการต่อ"

Private f109_service As clsF109_DAO
Private f109_data As clsF109_DTO

Private mTitleName As String
Private mLock As clsLockUI
Private mCArrayOrder As CgrdArray
Private mCArrayPay As CgrdArray
Private mCGridExOrder As CGridEX
Private mCGridExPay As CGridEX

Private FormMode As Enum_ScrMode
Private PayMode As Enum_ScrMode

Private currTopPos As Double
Private currLeftPos As Double
Private blnVisFrame() As Boolean

Private last_f109_no As String

Private Enum MENU_FORM
   TAB_ORDER = 0
   TAB_RESERVE
   TAB_BAIL
   TAB_PAY
   TAB_NAME
   TAB_COUNT
End Enum

Private Enum GRID_DATA
   COL_F109_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL_GRID
   COL_PRICE
   COL_TOTAL_PRICE
   COL_COUNT
End Enum

Private Enum GRID_DATA_E
   COL_F109_D_ID = GRID_DATA.COL_COUNT
   COL_F101_D_ID
   COL_UNIT_ID
   COL_PC_COUNTRY
   COL_ORDER_DETAIL
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_EQ_MAKE_CODE
   COL_EQ_MAKE_NAME
   COL_EQ_MODEL_CODE
   COL_EQ_MODEL_NAME
   COL_COUNT
End Enum

Private Enum GRID_DATA_P
   COL_F109_P_ID = GRID_DATA.COL_COUNT
   COL_F101_P_ID
   COL_UNIT_ID
   COL_PC_COUNTRY
   COL_ORDER_DETAIL
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_OFF_EQ_PROPERTY
   COL_OFF_EQ_MODEL
   COL_COUNT
End Enum

Private Enum GRID_DATA_S
   COL_F109_S_ID = GRID_DATA.COL_COUNT
   COL_F101_S_ID
   COL_OFF_EQ_ID
   COL_UNIT
   COL_SERVICE_DESC
   COL_SERVICE_DESC_INS
   COL_COUNT
End Enum

Private Enum GRID_DATA_PAY
   COL_PERIOD_NO = 0
   COL_PERIOD_AMT
   COL_MINUS_INSUR_AMT
   COL_TOTAL_AMT
   COL_PERIOD_ID
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   F109_NO_TXT
   F101
   F101_NO_TXT
   SUPPLIER
   SUPPLIER_NO_TXT
   TOTAL_AMOUNT
   ADVANCE_AMOUNT
   BAIL_AMOUNT
   CHEQUE_AMOUNT
   INSUR_AMOUNT
   EQUIP_MAKE
   EQUIP_MAKE_NO_TXT
   EQUIP_MODEL
   EQUIP_MODEL_NO_TXT
   GRD_ORDER
   GRD_PAY
   COMPOUND
   BAIL
   BAIL_C
   BAIL_B
   BAIL_T
   BAIL_O
   PAY
   PAY_FULL
   PAY_PERD
   PAY_A
   PAY_T
   PAY_O
End Enum

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = mTitleName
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         mTitleName = FORM_TITLE & "ซื้อขาย"
      
      Case gAppType.App_Part_Type_S
         mTitleName = FORM_TITLE & "จ้าง"
   End Select
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Call SetServiceCode
   
   Call InitForm_Style(Me, True, True, True)
   Call LoadControl
   Call InitGridOrder
   Call InitGridPay
   
   PayMode = initial
   FormMode = initial
   
   Call SetPayMode(PayMode)
   Call SetFormMode(FormMode)
   Call SetFrameSelect(MENU_FORM.TAB_ORDER)
    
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
   Set mCArrayOrder = Nothing
   Set mCArrayPay = Nothing
   Set mCGridExOrder = Nothing
   Set mCGridExPay = Nothing
   Set f109_service = Nothing
   Set f109_data = Nothing
   
   RaiseEvent UnloadForm
End Sub

Private Sub InitGridOrder()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Dim i As Integer
   Dim colInit As Integer
   
   Set mCArrayOrder = New CgrdArray
   Set mCGridExOrder = New CGridEX
   
   Call Grid_Init_Default(grdOrder, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 35, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาหน่วยละ", 20, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เป็นเงินทั้งสิ้น", 20, jgexAlignRight)
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         colInit = GRID_DATA_E.COL_COUNT
         
      Case gAppType.App_Part_Type_P
         colInit = GRID_DATA_P.COL_COUNT
         
      Case gAppType.App_Part_Type_S
         colInit = GRID_DATA_S.COL_COUNT
   End Select
   
   For i = 0 To colInit - GRID_DATA.COL_COUNT - 1
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Next
                                      
   m_TotalWidth = 100
   
   Call CrateGrid(grdOrder, m_GXColumns, m_TotalWidth, 310)
   Call mCArrayOrder.init(colInit)
   Call mCGridExOrder.InitObject(grdOrder, mCArrayOrder, , False)
   
   mCGridExOrder.AutoSortColumn = False
   mCGridExOrder.NotColumnResize = True
   
   mCArrayOrder.Clear
   mCGridExOrder.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridOrder")
   Err.Raise gErrhandler.LastErrNo, "InitGridOrder", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridPay()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCArrayPay = New CgrdArray
   Set mCGridExPay = New CGridEX
   
   Call Grid_Init_Default(grdPay, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ต้องจ่ายตามงวด", 25, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หักเงินประกันผลงานเป็นเงิน", 25, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ต้องจ่ายสุทธิ", 30, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
                                       
   m_TotalWidth = 100
   
   Call CrateGrid(grdPay, m_GXColumns, m_TotalWidth, 285)
   Call mCArrayPay.init(GRID_DATA_PAY.COL_COUNT)
   Call mCGridExPay.InitObject(grdPay, mCArrayPay, , False)
   
   mCGridExPay.AutoSortColumn = False
   mCGridExPay.NotColumnResize = True
   
   mCArrayPay.Clear
   mCGridExPay.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridPay")
   Err.Raise gErrhandler.LastErrNo, "InitGridPay", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim tabIndex As Integer
   Dim frmUI As control
   Dim tmpCarray As CgrdArray
   Dim blnPartTypeS As Boolean
   
   Set f109_service = New clsF109_DAO
   Set f109_data = New clsF109_DTO
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      blnPartTypeS = True
   End If
   
   Call SetTabIndex(txtF109, tabIndex)
   Call SetTabIndex(cmdF109, tabIndex)
   Call SetTabIndex(mskStartDate, tabIndex)
   Call SetTabIndex(cmdStartDate, tabIndex)
   Call SetTabIndex(mskEndDate, tabIndex)
   Call SetTabIndex(cmdEndDate, tabIndex)
   Call SetTabIndex(mskF109Date, tabIndex)
   Call SetTabIndex(cmdF109Date, tabIndex)
   Call SetTabIndex(txtConLoc, tabIndex)
   Call SetTabIndex(txtF101, tabIndex)
   Call SetTabIndex(cmdF101, tabIndex)
   Call SetTabIndex(txtConPeriod, tabIndex)
   Call SetTabIndex(cboConPeriodType, tabIndex)
   Call SetTabIndex(txtSupplierCode, tabIndex)
   Call SetTabIndex(cmdSupplier, tabIndex)
   Call SetTabIndex(mskFinConDate, tabIndex)
   Call SetTabIndex(cmdFinConDate, tabIndex)
   
   Call SetTabIndex(tabMenu, tabIndex)
   
   Call SetTabIndex(grdOrder, tabIndex)
   Call SetTabIndex(txtEqMakeCode, tabIndex)
   Call SetTabIndex(cmdEqMakeCode, tabIndex)
   Call SetTabIndex(txtEqModelCode, tabIndex)
   Call SetTabIndex(cmdEqModelCode, tabIndex)
   Call SetTabIndex(txtPrice, tabIndex)
   Call SetTabIndex(txtCountry, tabIndex)
   Call SetTabIndex(cmdEditDetail, tabIndex)
   
   Call SetTabIndex(txtExpBudgetYear, tabIndex)
   Call SetTabIndex(txtHighwayNo, tabIndex)
   Call SetTabIndex(txtHighwayName, tabIndex)
   Call SetTabIndex(txtHighwayAmt, tabIndex)
   Call SetTabIndex(txtAppMoneyNo, tabIndex)
   Call SetTabIndex(mskAppMoneyDate, tabIndex)
   Call SetTabIndex(cmdAppMoneyDate, tabIndex)
   Call SetTabIndex(txtAppMoneyAmt, tabIndex)
   Call SetTabIndex(txtAllocateDocNo, tabIndex)
   Call SetTabIndex(mskAllocateDocDate, tabIndex)
   Call SetTabIndex(cmdAllocateDocDate, tabIndex)
   Call SetTabIndex(chkCompoundFlag, tabIndex)
   Call SetTabIndex(txtCompoundYearFr, tabIndex)
   Call SetTabIndex(txtCompoundYearTo, tabIndex)
   Call SetTabIndex(txtApprCompoundNo, tabIndex)
   Call SetTabIndex(mskApprCompoundDate, tabIndex)
   Call SetTabIndex(cmdApprCompoundDate, tabIndex)
   Call SetTabIndex(txtApprCompoundAmt, tabIndex)
   
   Call SetTabIndex(txtBailPercent, tabIndex)
   Call SetTabIndex(optBailTypeC, tabIndex)
   Call SetTabIndex(txtCashDesc, tabIndex)
   Call SetTabIndex(optBailTypeT, tabIndex)
   Call SetTabIndex(cboBankName, tabIndex)
   Call SetTabIndex(txtChequeNo, tabIndex)
   Call SetTabIndex(mskChequeDate, tabIndex)
   Call SetTabIndex(cmdChequeDate, tabIndex)
   Call SetTabIndex(optBailTypeB, tabIndex)
   Call SetTabIndex(cboBailBankName, tabIndex)
   Call SetTabIndex(txtBailBbBranch, tabIndex)
   Call SetTabIndex(txtBailBbName, tabIndex)
   Call SetTabIndex(mskBailBbNo, tabIndex)
   Call SetTabIndex(mskBailBbDate, tabIndex)
   Call SetTabIndex(cmdBailBbDate, tabIndex)
   Call SetTabIndex(optBailTypeO, tabIndex)
   Call SetTabIndex(txtBailOtherDesc, tabIndex)
   Call SetTabIndex(txtFinePerday, tabIndex)
   Call SetTabIndex(txtFineDesc, tabIndex)
   Call SetTabIndex(txtFinePercent, tabIndex)
   
   Call SetTabIndex(optPayTypeFull, tabIndex)
   Call SetTabIndex(optPayTypePeriod, tabIndex)
   Call SetTabIndex(txtInsurPercent, tabIndex)
   Call SetTabIndex(grdPay, tabIndex)
   Call SetTabIndex(txtPeriodAmt, tabIndex)
   Call SetTabIndex(cmdAddDtl, tabIndex)
   Call SetTabIndex(cmdEditDtl, tabIndex)
   Call SetTabIndex(cmdDeleteDtl, tabIndex)
   Call SetTabIndex(cmdConfirmDtl, tabIndex)
   Call SetTabIndex(cmdCancelDtl, tabIndex)
   
   Call SetTabIndex(cboApproveName, tabIndex)
   Call SetTabIndex(cboCreateName, tabIndex)
   Call SetTabIndex(txtApprovePos, tabIndex)
   Call SetTabIndex(txtCreatePos, tabIndex)
   Call SetTabIndex(mskApproveDate, tabIndex)
   Call SetTabIndex(cmdApproveDate, tabIndex)
   Call SetTabIndex(cboBuyerName, tabIndex)
   Call SetTabIndex(cboVenderName, tabIndex)
   Call SetTabIndex(txtBuyerPos, tabIndex)
   Call SetTabIndex(txtVenderPos, tabIndex)
   Call SetTabIndex(cboAttestorBuyerName, tabIndex)
   Call SetTabIndex(cboAttVenderName, tabIndex)
   Call SetTabIndex(txtAttestorBuyerPos, tabIndex)
   Call SetTabIndex(txtAttVenderPos, tabIndex)
   
   Call SetTabIndex(cmdAdd, tabIndex)
   Call SetTabIndex(cmdEdit, tabIndex)
   Call SetTabIndex(cmdDelete, tabIndex)
   Call SetTabIndex(cmdSearch, tabIndex)
   Call SetTabIndex(cmdPrint, tabIndex)
   
   Call SetTabIndex(cmdSave, tabIndex)
   Call SetTabIndex(cmdCancel, tabIndex)
   Call SetTabIndex(cmdExit, tabIndex)

   Call SetTextBoxProperty(txtF109, 40, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtConLoc, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF101, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtConPeriod, 3, eNumberOnly, vbRightJustify, "999")
   Call SetTextBoxProperty(txtSupplierCode, 4, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtEqMakeCode, 3, eNumberOnly, vbLeftJustify, "999")
   Call SetTextBoxProperty(txtEqModelCode, 3, eNumberOnly, vbLeftJustify, "999")
   Call SetTextBoxProperty(txtPrice, 20, eCurrency, vbRightJustify)
   Call SetTextBoxProperty(txtCountry, 20, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtExpBudgetYear, 4, eNumberOnly, vbCenter, "9999")
   Call SetTextBoxProperty(txtHighwayNo, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtHighwayName, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtHighwayAmt, 20, eCurrency, vbRightJustify)
   Call SetTextBoxProperty(txtAppMoneyNo, 40, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtAppMoneyAmt, 20, eCurrency, vbRightJustify)
   Call SetTextBoxProperty(txtAllocateDocNo, 40, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtCompoundYearFr, 4, eNumberOnly, vbCenter, "9999")
   Call SetTextBoxProperty(txtCompoundYearTo, 4, eNumberOnly, vbCenter, "9999")
   Call SetTextBoxProperty(txtApprCompoundNo, 40, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtApprCompoundAmt, 20, eCurrency, vbRightJustify)
   
   Call SetTextBoxProperty(txtBailPercent, 6, eCurrency, vbCenter, "100.00")
   Call SetTextBoxProperty(txtCashDesc, 250, eNormal, vbLeftJustify)
   'Call SetTextBoxProperty(txtChequeNo, 10, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtChequeNo, 10, eFloating, vbLeftJustify, "9999999999")
   Call SetTextBoxProperty(txtBailBbBranch, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtBailBbName, 250, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtBailOtherDesc, 250, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtFinePercent, 6, eCurrency, vbRightJustify, "100.00")
   Call SetTextBoxProperty(txtFinePerday, 20, eCurrency, vbRightJustify)
   Call SetTextBoxProperty(txtFineDesc, 100, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtInsurPercent, 6, eCurrency, vbCenter, "100.00")
   Call SetTextBoxProperty(txtAdvancePercent, 6, eCurrency, vbCenter, "100.00")
   Call SetTextBoxProperty(txtAdvancePeriod, 4, eNumberHasComma, vbRightJustify, "9999")
   Call SetTextBoxProperty(txtBranchName, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtCashBbName, 250, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtOtherDesc, 250, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtPeriodAmt, 20, eCurrency, vbRightJustify)

   Call SetTextBoxProperty(txtApprovePos, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtCreatePos, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtBuyerPos, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtVenderPos, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtAttestorBuyerPos, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtAttVenderPos, 100, eNormal, vbLeftJustify)
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   
   cboApproveName.Clone = gCboOfficer
   cboAttestorBuyerName.Clone = gCboOfficer
   cboAttVenderName.Clone = gCboOfficer
   cboBuyerName.Clone = gCboOfficer
   cboCreateName.Clone = gCboOfficer
   cboVenderName.Clone = gCboOfficer
   
   cboApproveName.LockLevel = cbsOffice
   cboAttestorBuyerName.LockLevel = cbsOffice
   cboAttVenderName.LockLevel = cbsOffice
   cboBuyerName.LockLevel = cbsOffice
   cboCreateName.LockLevel = cbsOffice
   cboVenderName.LockLevel = cbsOffice
   
   cboApproveName.roleName = lblApproveName.Caption
   cboAttestorBuyerName.roleName = lblAttestorBuyerName.Caption
   cboAttVenderName.roleName = lblAttVenderName.Caption
   cboBuyerName.roleName = lblBuyerName.Caption
   cboCreateName.roleName = lblCreateName.Caption
   cboVenderName.roleName = lblVenderName.Caption
   
   Call cboConPeriodType.AddItemData(gExpectDate.WorkingName, , gExpectDate.Working)
   Call cboConPeriodType.AddItemData(gExpectDate.NonWorkingName, , gExpectDate.NonWorking)
   
   If blnPartTypeS Then
      Call cboConPeriodType.AddItemData(gExpectDate.monthName, , gExpectDate.month)
   End If
   
   mskStartDate = gConstMskDate
   mskEndDate = gConstMskDate
   mskF109Date = gConstMskDate
   mskFinConDate = gConstMskDate
   mskAppMoneyDate = gConstMskDate
   mskAllocateDocDate = gConstMskDate
   mskApprCompoundDate = gConstMskDate
   mskChequeDate = gConstMskDate
   mskBailBbDate = gConstMskDate
   mskApproveDate = gConstMskDate
   
   cmdStartDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdEndDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdF109Date.Picture = LoadResPicture("CALENDAR", 0)
   cmdFinConDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdAppMoneyDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdAllocateDocDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdApprCompoundDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdChequeDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdBailBbDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdApproveDate.Picture = LoadResPicture("CALENDAR", 0)
   
   fraOrder.BackColor = COLOR_TAB_PANEL
   fraReserve.BackColor = COLOR_TAB_PANEL
   fraReserveCompound.BackColor = COLOR_TAB_PANEL
   fraBail.BackColor = COLOR_TAB_PANEL
   fraPay.BackColor = COLOR_TAB_PANEL
   fraPayFull.BackColor = COLOR_TAB_PANEL
   fraPayPeriod.BackColor = COLOR_TAB_PANEL
   fraName.BackColor = COLOR_TAB_PANEL
   
   chkCompoundFlag.BackColor = COLOR_TAB_PANEL
   optPayTypeFull.BackColor = COLOR_TAB_PANEL
   optPayTypePeriod.BackColor = COLOR_TAB_PANEL
   optPayTypeA.BackColor = COLOR_TAB_PANEL
   optPayTypeT.BackColor = COLOR_TAB_PANEL
   optPayTypeO.BackColor = COLOR_TAB_PANEL
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         
         Dim finePerDayTop As Double
         
         finePerDayTop = txtFinePerday.Top
         
         If gCurrAppPartType = gAppType.App_Part_Type_E Then
            fraEq.BackColor = COLOR_TAB_PANEL
            fraAsset.Visible = False
         ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
            fraAsset.BackColor = COLOR_TAB_PANEL
            fraEq.Visible = False
         End If
         
         lblFinePerday.Visible = False
         txtFinePerday.Visible = False
         lblFineBath.Visible = False
         lblFineDesc.Visible = False
         txtFineDesc.Visible = False
         
         lblFinePercent.Top = finePerDayTop
         txtFinePercent.Top = finePerDayTop
         lblFinePercent2.Top = finePerDayTop
         
         lblSupplierName.Caption = lblSupplierName.Caption & " ผู้ขาย"
         fraPayFull.Caption = "ผู้ซื้อตกลงชำระเงินค่าสิ่งของแก่ผู้ขาย"
         lblBuyerName.Caption = "ผู้ซื้อ"
         lblVenderName.Caption = "ผู้ขาย"
         
      Case gAppType.App_Part_Type_S
         fraEq.Visible = False
         fraAsset.Visible = False
         
         lblCountry.Visible = False
         txtCountry.Visible = False
         
         lblFinePercent.Visible = False
         txtFinePercent.Visible = False
         lblFinePercent2.Visible = False
         
         txtOrderDetail.Multiline = True
         txtOrderDetail.Height = 690
         
         lblSupplierName.Caption = lblSupplierName.Caption & " ผู้รับจ้าง"
         fraPayFull.Caption = "ผู้จ้างตกลงชำระเงินค่าสิ่งของแก่ผู้รับจ้าง"
         lblBuyerName.Caption = "ผู้ว่าจ้าง"
         lblVenderName.Caption = "ผู้รับจ้าง"
   End Select
   
   currTopPos = fraOrder.Top
   currLeftPos = fraOrder.Left
   fraReserve.Top = currTopPos
   fraReserve.Left = currLeftPos
   fraBail.Top = currTopPos
   fraBail.Left = currLeftPos
   fraPay.Top = currTopPos
   fraPay.Left = currLeftPos
   fraName.Top = currTopPos
   fraName.Left = currLeftPos
   ReDim blnVisFrame(MENU_FORM.TAB_COUNT) As Boolean
   
   tabMenu.FixWidth = False
   tabMenu.TabStop = True
   Call tabMenu.AddMenu(TAB_1_ORDER)
   Call tabMenu.AddMenu(TAB_2_RESERVE)
   Call tabMenu.AddMenu(TAB_3_BAIL)
   Call tabMenu.AddMenu(TAB_4_PAY)
   Call tabMenu.AddMenu(TAB_5_NAME)
   Call tabMenu.ShowMenu
   
   optPayTypeFull.value = True
   LABEL_VAT_TOP = lblTotalVatAmt.Top
   lblTotalVatAmt.Caption = LABEL_VAT
   
   mskBailBbNo.Mask = gConstAccountFormat
   mskCashBbNo.Mask = gConstAccountFormat
   
   mskBailBbNo.Text = gConstAccount
   mskCashBbNo.Text = gConstAccount
   
   Call LoadCboBank(cboBailBankName, tmpCarray, False)
   Call CopyCombo(cboBailBankName, cboCashBankName)
   Call CopyCombo(cboBailBankName, cboBankName)
   
   Call SetDocStatus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceCode()
On Error GoTo ErrHandle

   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdPrint.tag = SERVICE_CODE_PRINT
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableServiceCode()
On Error GoTo ErrHandle

   If Not mLock Is Nothing Then mLock.UnlockUI
   
   cmdAdd.Enabled = IIf(cmdAdd.Enabled, cBoolTag(cmdAdd.tag), False)
   cmdEdit.Enabled = IIf(cmdEdit.Enabled, cBoolTag(cmdEdit.tag), False)
   cmdDelete.Enabled = IIf(cmdDelete.Enabled, cBoolTag(cmdDelete.tag), False)
   cmdSearch.Enabled = IIf(cmdSearch.Enabled, cBoolTag(cmdSearch.tag), False)
   cmdPrint.Enabled = IIf(cmdPrint.Enabled, cBoolTag(cmdPrint.tag), False)
   
   cmdF109.Enabled = IIf(cmdF109.Enabled, cBoolTag(cmdSearch.tag), False)
   
   If Not mLock Is Nothing Then mLock.LockUI
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextBoxProperty(txtUI As SmartTextBox, _
                               ByVal maxLength As Integer, _
                               ByVal inputStyle As eInputStyle, _
                               ByVal alignMent As AlignmentConstants, _
                               Optional ByVal maxVal As String = gConstFormat_16Digit)
On Error GoTo ErrHandle

   txtUI.maxLength = maxLength
   txtUI.inputStyle = inputStyle
   txtUI.alignMent = alignMent
   
   If inputStyle = eNumberOnly Or inputStyle = eNumberHasComma Then
      txtUI.MaxValue = CInt(maxVal)
   ElseIf inputStyle = eCurrency Or inputStyle = eFloating Then
      txtUI.MaxValue = CDbl(maxVal)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextBoxProperty")
   Err.Raise gErrhandler.LastErrNo, "SetTextBoxProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetFrameSelect(ByVal selectIndex As MENU_FORM)
On Error GoTo ErrHandle
    
    Dim i As Integer
    Dim Index As Integer
    
    For i = 0 To MENU_FORM.TAB_COUNT - 1
         blnVisFrame(i) = False
    Next
    
    blnVisFrame(selectIndex) = True
    Index = selectIndex
    
    fraOrder.Visible = blnVisFrame(MENU_FORM.TAB_ORDER)
    fraReserve.Visible = blnVisFrame(MENU_FORM.TAB_RESERVE)
    fraBail.Visible = blnVisFrame(MENU_FORM.TAB_BAIL)
    fraPay.Visible = blnVisFrame(MENU_FORM.TAB_PAY)
    fraName.Visible = blnVisFrame(MENU_FORM.TAB_NAME)
    
    tabMenu.Selected(Index) = True
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetFrameSelect")
    Err.Raise gErrhandler.LastErrNo, "SetFrameSelect", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   
   Dim blnHaveOrderData As Boolean
   Dim blnHavePayData As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True
      
      Case Enum_ScrMode.Add
         blnAdd = True
      
      Case Enum_ScrMode.edit
         blnEdit = True
      
      Case Enum_ScrMode.Ready
         blnReady = True
   End Select

   If mCArrayOrder.ItemCount > 0 Then blnHaveOrderData = True
   If mCArrayPay.ItemCount > 0 Then blnHavePayData = True
   
   txtF109.Locked = False
   cmdF109.Enabled = blnInit Or blnReady
   mskStartDate.Enabled = blnAdd Or blnEdit
   cmdStartDate.Enabled = blnAdd Or blnEdit
   mskEndDate.Enabled = blnAdd Or blnEdit
   cmdEndDate.Enabled = blnAdd Or blnEdit
   mskF109Date.Enabled = blnAdd Or blnEdit
   cmdF109Date.Enabled = blnAdd Or blnEdit
   txtConLoc.Locked = blnInit Or blnReady
   txtF101.Locked = Not blnAdd
   cmdF101.Enabled = blnAdd
   txtConPeriod.Locked = blnInit Or blnReady
   cboConPeriodType.Enabled = blnAdd Or blnEdit
   txtSupplierCode.Locked = True
   cmdSupplier.Enabled = False
   mskFinConDate.Enabled = blnAdd Or blnEdit
   cmdFinConDate.Enabled = blnAdd Or blnEdit
   
   grdOrder.Enabled = Not blnInit And blnHaveOrderData
   txtPrice.Locked = blnInit Or blnReady Or Not blnHaveOrderData
   txtCountry.Locked = blnInit Or blnReady Or Not blnHaveOrderData
   cmdEditDetail.Enabled = (blnAdd Or blnEdit) And blnHaveOrderData
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         txtEqMakeCode.Locked = blnInit Or blnReady Or Not blnHaveOrderData
         cmdEqMakeCode.Enabled = (blnAdd Or blnEdit) And blnHaveOrderData
         txtEqModelCode.Locked = blnInit Or blnReady Or Not blnHaveOrderData
         cmdEqModelCode.Enabled = (blnAdd Or blnEdit) And blnHaveOrderData

      Case gAppType.App_Part_Type_P
         txtOffEqProperty.Locked = blnInit Or blnReady Or Not blnHaveOrderData
         txtOffEqModel.Locked = blnInit Or blnReady Or Not blnHaveOrderData
   End Select
   
   txtExpBudgetYear.Locked = blnInit Or blnReady
   txtHighwayNo.Locked = blnInit Or blnReady
   txtHighwayName.Locked = blnInit Or blnReady
   txtHighwayAmt.Locked = blnInit Or blnReady
   txtAppMoneyNo.Locked = blnInit Or blnReady
   mskAppMoneyDate.Enabled = blnAdd Or blnEdit
   cmdAppMoneyDate.Enabled = blnAdd Or blnEdit
   txtAppMoneyAmt.Locked = blnInit Or blnReady
   txtAllocateDocNo.Locked = blnInit Or blnReady
   mskAllocateDocDate.Enabled = blnAdd Or blnEdit
   cmdAllocateDocDate.Enabled = blnAdd Or blnEdit
   chkCompoundFlag.Enabled = blnAdd Or blnEdit
   
   txtBailPercent.Locked = blnInit Or blnReady
   optBailTypeC.Enabled = blnAdd Or blnEdit
   optBailTypeT.Enabled = blnAdd Or blnEdit
   optBailTypeB.Enabled = blnAdd Or blnEdit
   optBailTypeO.Enabled = blnAdd Or blnEdit
   txtFinePercent.Locked = blnInit Or blnReady
   txtFinePerday.Locked = blnInit Or blnReady
   txtFineDesc.Locked = blnInit Or blnReady
   
   optPayTypeFull.Enabled = blnAdd Or blnEdit
   optPayTypePeriod.Enabled = blnAdd Or blnEdit
   optPayTypeA.Enabled = blnAdd Or blnEdit
   optPayTypeT.Enabled = blnAdd Or blnEdit
   optPayTypeO.Enabled = blnAdd Or blnEdit
   
   cboApproveName.Enabled = blnAdd Or blnEdit
   cboCreateName.Enabled = blnAdd Or blnEdit
   txtApprovePos.Locked = blnInit Or blnReady
   txtCreatePos.Locked = blnInit Or blnReady
   mskApproveDate.Enabled = blnAdd Or blnEdit
   cmdApproveDate.Enabled = blnAdd Or blnEdit
   cboBuyerName.Enabled = blnAdd Or blnEdit
   cboVenderName.Enabled = blnAdd Or blnEdit
   txtBuyerPos.Locked = blnInit Or blnReady
   txtVenderPos.Locked = blnInit Or blnReady
   cboAttestorBuyerName.Enabled = blnAdd Or blnEdit
   cboAttVenderName.Enabled = blnAdd Or blnEdit
   txtAttestorBuyerPos.Locked = blnInit Or blnReady
   txtAttVenderPos.Locked = blnInit Or blnReady
   
   cmdAdd.Enabled = blnInit Or blnReady
   cmdEdit.Enabled = blnReady
   cmdDelete.Enabled = blnReady
   cmdSearch.Enabled = blnInit Or blnReady
   cmdPrint.Enabled = blnReady
   cmdSave.Enabled = blnAdd Or blnEdit
   cmdCancel.Enabled = blnAdd Or blnEdit
   cmdExit.Enabled = blnInit Or blnReady

   cmdAdd.Visible = Not blnEdit
   cmdEdit.Visible = blnEdit Or blnReady
   cmdDelete.Visible = blnReady
   cmdSearch.Visible = blnInit Or blnReady
   cmdPrint.Visible = blnReady
   cmdSave.Visible = blnAdd Or blnEdit
   cmdCancel.Visible = blnAdd Or blnEdit
   cmdExit.Visible = blnInit Or blnReady
   
   Call SetChkCompound
   Call SetOptionBail
   Call SetOptionPay
   
   cmdAddDtl.Enabled = False
   cmdEditDtl.Enabled = False
   cmdDeleteDtl.Enabled = False
   cmdConfirmDtl.Enabled = False
   cmdCancelDtl.Enabled = False
   
   txtPeriodAmt.Locked = True
   
   cmdEditDtl.Visible = True
   cmdDeleteDtl.Visible = True
   cmdConfirmDtl.Visible = False
   cmdCancelDtl.Visible = False
   
   grdPay.Enabled = blnHavePayData
   
   Call SetDocStatus
   Call SetEnableServiceCode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetPayMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnReady As Boolean
   
   Dim blnHaveData As Boolean
   Dim blnHaveF101 As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True
      
      Case Enum_ScrMode.Add
         blnAdd = True
      
      Case Enum_ScrMode.Ready
         blnReady = True
   End Select

   If mCArrayOrder.ItemCount > 0 Then blnHaveData = True
   If f109_data.GET_F101_ID <> "" Then blnHaveF101 = True
   
   grdPay.Enabled = Not (blnInit Or blnAdd) And blnHaveData
   
   cmdAddDtl.Enabled = (blnInit Or blnReady) And blnHaveF101
   cmdEditDtl.Enabled = blnReady
   cmdDeleteDtl.Enabled = blnReady
   cmdConfirmDtl.Enabled = blnAdd
   cmdCancelDtl.Enabled = blnAdd
   
   txtPeriodAmt.Locked = blnInit
   
   cmdEditDtl.Visible = Not blnAdd
   cmdDeleteDtl.Visible = Not blnAdd
   cmdConfirmDtl.Visible = blnAdd
   cmdCancelDtl.Visible = blnAdd

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPayMode")
   Err.Raise gErrhandler.LastErrNo, "SetPayMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusControl(frmUI As control)
On Error GoTo ErrHandle

   If TypeOf frmUI Is SmartTextBox Or _
      TypeOf frmUI Is CommandButton Or _
      TypeOf frmUI Is MaskEdBox Or _
      TypeOf frmUI Is ComboSelect Or _
      TypeOf frmUI Is ComboBox Or _
      TypeOf frmUI Is GridEX Or _
      TypeOf frmUI Is CheckBox Or _
      TypeOf frmUI Is OptionButton Then
      
      If Not mLock Is Nothing Then mLock.UnlockUI
      If frmUI.Visible And frmUI.Enabled Then
         frmUI.SetFocus
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetDocStatus()
On Error GoTo ErrHandle
   
   Dim blnDocStatusY As Boolean
   Dim blnNoStatus As Boolean
   Dim blnReady As Boolean
   
   If f109_data.GET_DOC_STATUS = "" Then
      blnNoStatus = True
   ElseIf f109_data.GET_DOC_STATUS = FLAG_Y Then
      blnDocStatusY = True
   End If
   
   If FormMode = Ready Then blnReady = True

   cmdEdit.Enabled = Not blnDocStatusY And blnReady
   cmdDelete.Enabled = Not blnDocStatusY And blnReady
   
   lblStatus.Caption = IIf(blnNoStatus, "", LABEL_DOC_STATUS & _
                       IIf(blnDocStatusY, LABEL_DOC_STATUS_Y, LABEL_DOC_STATUS_N))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetSupplierByF101()
On Error GoTo ErrHandle
   
   Dim blnSupplier As Boolean
   
   If f109_data.GET_F101_ID <> "" And _
      f109_data.GET_F122_R_ID = "" And _
      f109_data.GET_TENDER_R_ID = "" Then
      blnSupplier = True
   End If
   
   txtSupplierCode.Locked = Not blnSupplier
   cmdSupplier.Enabled = blnSupplier
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSupplierByF101")
   Err.Raise gErrhandler.LastErrNo, "SetSupplierByF101", gErrhandler.LastErrMsg
End Sub

Private Sub SetChkCompound()
On Error GoTo ErrHandle

   Dim blnChkCompound As Boolean
   Dim colorLblCompound As String
   
   blnChkCompound = CBool(chkCompoundFlag.value) And _
                    (chkCompoundFlag.Enabled Or _
                    (FormMode = Add) Or _
                    (FormMode = edit))
   colorLblCompound = IIf(blnChkCompound, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   
   txtCompoundYearFr.Locked = Not blnChkCompound
   txtCompoundYearTo.Locked = Not blnChkCompound
   txtApprCompoundNo.Locked = Not blnChkCompound
   mskApprCompoundDate.Enabled = blnChkCompound
   cmdApprCompoundDate.Enabled = blnChkCompound
   txtApprCompoundAmt.Locked = Not blnChkCompound
   
   lblCompoundYearFr.ForeColor = colorLblCompound
   lblCompoundYearTo.ForeColor = colorLblCompound
   lblApprCompoundNo.ForeColor = colorLblCompound
   lblApprCompoundDate.ForeColor = colorLblCompound
   lblApprCompoundAmt.ForeColor = colorLblCompound

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetChkCompound")
   Err.Raise gErrhandler.LastErrNo, "SetChkCompound", gErrhandler.LastErrMsg
End Sub

Private Sub SetOptionBail()
On Error GoTo ErrHandle

   Dim blnOptBailC As Boolean
   Dim blnOptBailT As Boolean
   Dim blnOptBailB As Boolean
   Dim blnOptBailO As Boolean
   
   Dim colorLblC As String
   Dim colorLblT As String
   Dim colorLblB As String
   Dim colorLblO As String
   
   Dim blnModeEnable As Boolean
   If FormMode = Add Or FormMode = edit Then blnModeEnable = True
   
   blnOptBailC = optBailTypeC.value And (optBailTypeC.Enabled Or blnModeEnable)
   blnOptBailT = optBailTypeT.value And (optBailTypeT.Enabled Or blnModeEnable)
   blnOptBailB = optBailTypeB.value And (optBailTypeB.Enabled Or blnModeEnable)
   blnOptBailO = optBailTypeO.value And (optBailTypeO.Enabled Or blnModeEnable)
   
   txtCashDesc.Locked = Not blnOptBailC
   
   cboBankName.Enabled = optBailTypeT
   txtChequeNo.Locked = Not optBailTypeT
   mskChequeDate.Enabled = optBailTypeT
   cmdChequeDate.Enabled = optBailTypeT
   
   cboBailBankName.Enabled = blnOptBailB
   txtBailBbBranch.Locked = Not blnOptBailB
   txtBailBbName.Locked = Not blnOptBailB
   mskBailBbNo.Enabled = blnOptBailB
   mskBailBbDate.Enabled = blnOptBailB
   cmdBailBbDate.Enabled = blnOptBailB
   
   txtBailOtherDesc.Locked = Not blnOptBailO
   
   colorLblC = IIf(blnOptBailC, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   colorLblT = IIf(blnOptBailT, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   colorLblB = IIf(blnOptBailB, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   colorLblO = IIf(blnOptBailO, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   
   optBailTypeC.ForeColor = colorLblC
   
   optBailTypeT.ForeColor = colorLblT
   lblChequeNo.ForeColor = colorLblT
   lblChequeDate.ForeColor = colorLblT
   
   optBailTypeB.ForeColor = colorLblB
   lblBailBbBranch.ForeColor = colorLblB
   lblBailBbName.ForeColor = colorLblB
   lblBailBbNo.ForeColor = colorLblB
   lblBailBbDate.ForeColor = colorLblB
   
   optBailTypeO.ForeColor = colorLblO

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOptionBail")
   Err.Raise gErrhandler.LastErrNo, "SetOptionBail", gErrhandler.LastErrMsg
End Sub

Private Sub SetOptionPay()
On Error GoTo ErrHandle
  
   Dim blnPayFull As Boolean
   Dim blnPayPeriod As Boolean
   
   Dim colorLblPeriod As String
   
   blnPayFull = optPayTypeFull.value
   blnPayPeriod = optPayTypePeriod.value
   colorLblPeriod = CONST_TEXT_BLACK   'IIf(blnPayPeriod, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   
   fraPayPeriod.Visible = blnPayPeriod

   lblInsurPercent.ForeColor = colorLblPeriod
   txtInsurPercent.Locked = (FormMode = initial) Or (FormMode = Ready)
                            ' Or Not blnPayPeriod

   PayMode = initial
   Call SetPayMode(PayMode)
   
   If blnPayFull Then
      Call SetOptionPayFull
   End If
   
   If blnPayPeriod Then
      'Call SetFocusControl(txtInsurPercent)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOptionPay")
   Err.Raise gErrhandler.LastErrNo, "SetOptionPay", gErrhandler.LastErrMsg
End Sub

Private Sub SetOptionPayFull()
On Error GoTo ErrHandle
   
   Dim blnOptPayFull As Boolean
   Dim blnOptPayA As Boolean
   Dim blnOptPayT As Boolean
   Dim blnOptPayO As Boolean
   
   Dim colorLblA As String
   Dim colorLblT As String
   Dim colorLblO As String
   
   blnOptPayFull = optPayTypeFull.value And (optPayTypeFull.Enabled Or (FormMode = Add) Or (FormMode = edit))
   
   blnOptPayA = optPayTypeA.value And blnOptPayFull
   blnOptPayT = optPayTypeT.value And blnOptPayFull
   blnOptPayO = optPayTypeO.value And blnOptPayFull
   
   txtAdvancePercent.Locked = Not blnOptPayA
   txtAdvancePeriod.Locked = Not blnOptPayA
   
   cboCashBankName.Enabled = blnOptPayT
   txtBranchName.Locked = Not blnOptPayT
   txtCashBbName.Locked = Not blnOptPayT
   mskCashBbNo.Enabled = blnOptPayT
      
   txtOtherDesc.Locked = Not blnOptPayO
   
   colorLblA = IIf(blnOptPayA, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   colorLblT = IIf(blnOptPayT, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   colorLblO = IIf(blnOptPayO, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   
   optPayTypeA.ForeColor = colorLblA
   lblAdvancePeriod.ForeColor = colorLblA

   optPayTypeT.ForeColor = colorLblT
   lblBranchName.ForeColor = colorLblT
   lblCashBbName.ForeColor = colorLblT
   lblCashBbNo.ForeColor = colorLblT
   
   optPayTypeO.ForeColor = colorLblO
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOptionPayFull")
   Err.Raise gErrhandler.LastErrNo, "SetOptionPayFull", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal clearType As TYPE_UI = TYPE_UI.ALL, Optional ByVal byRecursive As Boolean = False)
On Error GoTo ErrHandle
   
   Select Case clearType
      Case TYPE_UI.ALL
         f109_data.SET_F109_NO = ""
         Call ClearUI(F109_NO_TXT, True)
         
         Call SetUI(ALL)
         
      Case TYPE_UI.F109_NO_TXT
         f109_data.SET_F109_ID = ""
         f109_data.SET_START_BARGAIN_DATE = ""
         f109_data.SET_END_BARGAIN_DATE = ""
         f109_data.SET_F109_DATE = ""
         f109_data.SET_CONSIGN_LOC = ""
         f109_data.SET_FINISH_CONSIGN_DATE = ""
         
         f109_data.SET_EXP_BUDGET_YEAR = ""
         f109_data.SET_HIGHWAY_NO = ""
         f109_data.SET_HIGHWAY_NAME = ""
         f109_data.SET_HIGHWAY_AMT = ""
         f109_data.SET_APP_MONEY_NO = ""
         f109_data.SET_APP_MONEY_DATE = ""
         f109_data.SET_APP_MONEY_AMT = ""
         f109_data.SET_ALLOCATE_DOC_NO = ""
         f109_data.SET_ALLOCATE_DOC_DATE = ""
         f109_data.SET_COMPOUND_FLAG = FLAG_N
         f109_data.SET_DOC_STATUS = ""
         f109_data.SET_PAY_TYPE = gF109Pay.Full
         f109_data.SET_APPROVE_NAME = ""
         f109_data.SET_CREATE_NAME = ""
         f109_data.SET_APPROVE_POS = ""
         f109_data.SET_CREATE_POS = ""
         f109_data.SET_APPROVE_DATE = ""
         f109_data.SET_BUYER_NAME = ""
         f109_data.SET_VENDER_NAME = ""
         f109_data.SET_BUYER_POS = ""
         f109_data.SET_VENDER_POS = ""
         f109_data.SET_ATTESTOR_BUYER_NAME = ""
         f109_data.SET_ATTESTOR_VENDER_NAME = ""
         f109_data.SET_ATTESTOR_BUYER_POS = ""
         f109_data.SET_ATTESTOR_VENDER_POS = ""
         
         f109_data.SET_CREATE_USER = ""
         f109_data.SET_CREATE_DATETIME = ""
         f109_data.SET_UPDATE_USER = ""
         f109_data.SET_UPDATE_DATETIME = ""
         
         Call ClearUI(F101, True)
         Call ClearUI(COMPOUND, True)
         Call ClearUI(BAIL, True)
         Call ClearUI(PAY, True)
         
         If Not byRecursive Then
            Call SetUI(F109_NO_TXT)
         End If
         
      Case TYPE_UI.F101
         f109_data.SET_F101_NO = ""
         Call ClearUI(F101_NO_TXT, True)
         
         If Not byRecursive Then
            Call SetUI(F101)
         End If
         
      Case TYPE_UI.F101_NO_TXT
         f109_data.SET_F101_ID = ""
         f109_data.SET_F101_DATE = ""
         f109_data.SET_CONSIGN_PERIOD = ""
         f109_data.SET_CONSIGN_PERIOD_TYPE = ""
         f109_data.SET_VAT_TYPE = ""
         f109_data.SET_VAT_RATE = ""
         f109_data.GET_F109_ARRAY_D.Clear
         Call ClearUI(SUPPLIER, True)
         Call ClearUI(TOTAL_AMOUNT, True)
         
         If Not byRecursive Then
            Call SetUI(F101_NO_TXT)
         End If
         
      Case TYPE_UI.SUPPLIER
         f109_data.SET_SUPPLIER_ID = ""
         f109_data.SET_SUPPLIER_CODE = ""
         Call ClearUI(SUPPLIER_NO_TXT, True)
         
         If Not byRecursive Then
            Call SetUI(SUPPLIER)
         End If
         
      Case TYPE_UI.SUPPLIER_NO_TXT
         f109_data.SET_SUPPLIER_NAME = ""
         
         If Not byRecursive Then
            Call SetUI(SUPPLIER_NO_TXT)
         End If
         
      Case TYPE_UI.TOTAL_AMOUNT
         f109_data.SET_TOTAL_AMT = ""
         f109_data.SET_TOTAL_AMT_VAT = ""
         
         If Not byRecursive Then
            Call SetUI(TOTAL_AMOUNT)
         End If
         
      Case TYPE_UI.INSUR_AMOUNT
         f109_data.SET_INSUR_AMT = ""
         
         If Not byRecursive Then
            Call SetUI(INSUR_AMOUNT)
         End If
         
      Case TYPE_UI.ADVANCE_AMOUNT
         f109_data.SET_ADVANCE_AMT = ""
         f109_data.SET_ADVANCE_AMT_REMAIN = ""
         
         If Not byRecursive Then
            Call SetUI(ADVANCE_AMOUNT)
         End If
      
      Case TYPE_UI.BAIL_AMOUNT
         f109_data.SET_BAIL_AMT = ""
         
         If Not byRecursive Then
            Call SetUI(BAIL_AMOUNT)
         End If
       
      Case TYPE_UI.CHEQUE_AMOUNT
         f109_data.SET_CHEQUE_AMT = ""
         
         If Not byRecursive Then
            Call SetUI(CHEQUE_AMOUNT)
         End If
         
      Case TYPE_UI.EQUIP_MAKE
         f109_data.SET_EQ_MAKE_CODE = ""
         Call ClearUI(EQUIP_MAKE_NO_TXT, True)
         
         If Not byRecursive Then
            Call SetUI(EQUIP_MAKE)
         End If
         
      Case TYPE_UI.EQUIP_MAKE_NO_TXT
         f109_data.SET_EQ_MAKE_NAME = ""
         
         If Not byRecursive Then
            Call SetUI(EQUIP_MAKE_NO_TXT)
         End If
         
      Case TYPE_UI.EQUIP_MODEL
         f109_data.SET_EQ_MODEL_CODE = ""
         Call ClearUI(EQUIP_MODEL_NO_TXT, True)
         
         If Not byRecursive Then
            Call SetUI(EQUIP_MODEL)
         End If
         
      Case TYPE_UI.EQUIP_MODEL_NO_TXT
         f109_data.SET_EQ_MODEL_NAME = ""
         
         If Not byRecursive Then
            Call SetUI(EQUIP_MODEL_NO_TXT)
         End If
         
      Case TYPE_UI.GRD_ORDER
         txtOrderDetail.Text = ""
         txtQuantity.Text = ""
         txtPrice.Text = ""
         txtTotalPrice.Text = ""
         txtCountry.Text = ""
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               txtEqTypeCode.Text = ""
               txtEqTypeName.Text = ""
               txtEqMakeCode.Text = ""
               txtEqMakeName.Text = ""
               txtEqModelCode.Text = ""
               txtEqModelName.Text = ""
               
            Case gAppType.App_Part_Type_P
               txtOffEqTypeCode.Text = ""
               txtOffEqTypeName.Text = ""
               txtAssetOffEqCode.Text = ""
               txtAssetOffEqName.Text = ""
               txtOffEqProperty.Text = ""
               txtOffEqModel.Text = ""
         End Select
         
      Case TYPE_UI.GRD_PAY
         txtPeriodNo.Text = ""
         txtMinusInsurAmt.Text = ""
         txtPeriodAmt.Text = ""
         txtTotalPeriodAmt.Text = ""
      
      Case TYPE_UI.COMPOUND
         f109_data.SET_COMPOUND_YEAR_FROM = ""
         f109_data.SET_COMPOUND_YEAR_TO = ""
         f109_data.SET_APPR_COMPOUND_NO = ""
         f109_data.SET_APPR_COMPOUND_DATE = ""
         f109_data.SET_APPR_COMPOUND_AMT = ""
         
         If Not byRecursive Then
            Call SetUI(COMPOUND)
         End If
         
      Case TYPE_UI.BAIL
         f109_data.SET_BAIL_PERCENT = ""
         f109_data.SET_FINE_PERCENT = ""
         f109_data.SET_FINE_PERDAY = ""
         f109_data.SET_FINE_DESC = ""
         f109_data.SET_BAIL_TYPE = ""
         Call ClearUI(BAIL_AMOUNT, True)
         Call ClearUI(BAIL_C, True)
         Call ClearUI(BAIL_B, True)
         Call ClearUI(BAIL_T, True)
         Call ClearUI(BAIL_O, True)
         
         If Not byRecursive Then
            Call SetUI(BAIL)
         End If
         
      Case TYPE_UI.BAIL_C
         f109_data.SET_CASH_DESC = ""
         
         If Not byRecursive Then
            Call SetUI(BAIL_C)
         End If
         
      Case TYPE_UI.BAIL_T
         f109_data.SET_BANK_NAME = ""
         f109_data.SET_CHEQUE_NO = ""
         f109_data.SET_CHEQUE_DATE = ""
         Call ClearUI(CHEQUE_AMOUNT, True)
         
         If Not byRecursive Then
            Call SetUI(BAIL_T)
         End If
         
      Case TYPE_UI.BAIL_B
         f109_data.SET_BAIL_BANK_NAME = ""
         f109_data.SET_BAIL_BB_BRANCH = ""
         f109_data.SET_BAIL_BB_NAME = ""
         f109_data.SET_BAIL_BB_NO = ""
         f109_data.SET_BAIL_BB_DATE = ""
         
         If Not byRecursive Then
            Call SetUI(BAIL_B)
         End If
         
      Case TYPE_UI.BAIL_O
         f109_data.SET_BAIL_OTHER_DESC = ""
      
         If Not byRecursive Then
            Call SetUI(BAIL_O)
         End If
      
      Case TYPE_UI.PAY
         f109_data.SET_INSUR_PERCENT = ""
         Call ClearUI(INSUR_AMOUNT, True)
         Call ClearUI(PAY_FULL, True)
         Call ClearUI(PAY_PERD, True)
         
         If Not byRecursive Then
            Call SetUI(PAY)
         End If
      
      Case TYPE_UI.PAY_FULL
         f109_data.SET_CASH_TYPE = ""
         Call ClearUI(PAY_A, True)
         Call ClearUI(PAY_T, True)
         Call ClearUI(PAY_O, True)
         
         If Not byRecursive Then
            Call SetUI(PAY_FULL)
         End If
         
      Case TYPE_UI.PAY_PERD
         f109_data.GET_F109_ARRAY_N.Clear
         
         If Not byRecursive Then
            Call SetUI(PAY_PERD)
         End If
         
      Case TYPE_UI.PAY_A
         f109_data.SET_ADVANCE_PERCENT = ""
         f109_data.SET_ADVANCE_PERIOD = ""
         Call ClearUI(ADVANCE_AMOUNT, True)
         
         If Not byRecursive Then
            Call SetUI(PAY_A)
         End If
         
      Case TYPE_UI.PAY_T
         f109_data.SET_CASH_BANK_NAME = ""
         f109_data.SET_BRANCH_NAME = ""
         f109_data.SET_CASH_BB_NAME = ""
         f109_data.SET_CASH_BB_NO = ""
         
         If Not byRecursive Then
            Call SetUI(PAY_T)
         End If
         
      Case TYPE_UI.PAY_O
         f109_data.SET_OTHER_DESC = ""
         
         If Not byRecursive Then
            Call SetUI(PAY_O)
         End If
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal setType As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim colOrder As Integer
   Dim pData() As String
   Dim tmpData() As String
   Dim blnNoData As Boolean
   
   Select Case setType
      Case TYPE_UI.ALL
         txtF109.Text = f109_data.GET_F109_NO
         Call SetUI(F109_NO_TXT)
         
      Case TYPE_UI.F109_NO_TXT
         mskStartDate.Text = ThaiDate(f109_data.GET_START_BARGAIN_DATE, , True)
         mskEndDate.Text = ThaiDate(f109_data.GET_END_BARGAIN_DATE, , True)
         mskF109Date.Text = ThaiDate(f109_data.GET_F109_DATE, , True)
         txtF101.Text = f109_data.GET_F101_NO
         txtConLoc.Text = f109_data.GET_CONSIGN_LOC
         txtF101Date.Text = ThaiDate(f109_data.GET_F101_DATE)
         txtConPeriod.Text = f109_data.GET_CONSIGN_PERIOD
         
         Select Case f109_data.GET_CONSIGN_PERIOD_TYPE
            Case gExpectDate.Working
               cboConPeriodType.Text = gExpectDate.WorkingName
            
            Case gExpectDate.NonWorking
               cboConPeriodType.Text = gExpectDate.NonWorkingName
            
            Case gExpectDate.month
               cboConPeriodType.Text = gExpectDate.monthName
            
            Case Else
               cboConPeriodType.TextClear
         End Select
         
         Select Case f109_data.GET_VAT_TYPE
            Case gVatType.IncVat
               lblTotalVatAmt.Caption = LABEL_VAT_Y & f109_data.GET_VAT_RATE & "% จำนวน"
               lblTotalVatAmt.Top = LABEL_VAT_TOP
               
            Case gVatType.ExcVat
               lblTotalVatAmt.Caption = LABEL_VAT_E & f109_data.GET_VAT_RATE & "% จำนวน"
               lblTotalVatAmt.Top = LABEL_VAT_TOP
               
            Case gVatType.NoVat
               lblTotalVatAmt.Caption = LABEL_VAT_N
               lblTotalVatAmt.Top = LABEL_VAT_TOP + 30
               
            Case Else
               lblTotalVatAmt.Caption = LABEL_VAT
               lblTotalVatAmt.Top = LABEL_VAT_TOP
         End Select
         
         mCArrayOrder.Clear
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               ReDim pData(GRID_DATA_E.COL_COUNT) As String
               colOrder = GET_F109_E.COL_EQ_TYPE_NAME
            
            Case gAppType.App_Part_Type_P
               ReDim pData(GRID_DATA_P.COL_COUNT) As String
               colOrder = GET_F109_P.COL_ASSET_OFF_EQ_NAME
            
            Case gAppType.App_Part_Type_S
               ReDim pData(GRID_DATA_S.COL_COUNT) As String
               colOrder = GET_F109_S.COL_SERVICE_DESC
         End Select
         
         For i = 1 To f109_data.GET_F109_ARRAY_D.ItemCount
            If Not f109_data.GetRowDataDetail(F109_ARRAY.DETAIL_ORDER, tmpData, i) Then GoTo BEFORE_EXIT
            pData(GRID_DATA.COL_F109_ORDER_NO) = Format_Number(tmpData(GET_F109.COL_F109_ORDER_NO), 0, , True)
            pData(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(GET_F109.COL_QUANTITY), 0, , True)
            pData(GRID_DATA.COL_UNIT_NAME) = tmpData(GET_F109.COL_UNIT_NAME)
            pData(GRID_DATA.COL_PRICE) = Format_Number(tmpData(GET_F109.COL_PRICE), , , True)
            pData(GRID_DATA.COL_TOTAL_PRICE) = Format_Number(val(tmpData(GET_F109.COL_PRICE)) * val(tmpData(GET_F109.COL_QUANTITY)), , , True)
            
            Select Case gCurrAppPartType
               Case gAppType.App_Part_Type_E
                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_F109_E.COL_ORDER_DETAIL) <> "", _
                                                     tmpData(GET_F109_E.COL_ORDER_DETAIL), _
                                                     tmpData(colOrder))
                  
                  pData(GRID_DATA_E.COL_F109_D_ID) = tmpData(GET_F109_E.COL_F109_D_ID)
                  pData(GRID_DATA_E.COL_F101_D_ID) = tmpData(GET_F109_E.COL_F101_D_ID)
                  pData(GRID_DATA_E.COL_UNIT_ID) = tmpData(GET_F109_E.COL_UNIT_ID)
                  pData(GRID_DATA_E.COL_ORDER_DETAIL) = tmpData(GET_F109_E.COL_ORDER_DETAIL)
                  pData(GRID_DATA_E.COL_PC_COUNTRY) = tmpData(GET_F109_E.COL_PC_COUNTRY)
                  pData(GRID_DATA_E.COL_EQ_TYPE_CODE) = tmpData(GET_F109_E.COL_EQ_TYPE_CODE)
                  pData(GRID_DATA_E.COL_EQ_TYPE_NAME) = tmpData(GET_F109_E.COL_EQ_TYPE_NAME)
                  pData(GRID_DATA_E.COL_EQ_MAKE_CODE) = tmpData(GET_F109_E.COL_EQ_MAKE_CODE)
                  pData(GRID_DATA_E.COL_EQ_MAKE_NAME) = tmpData(GET_F109_E.COL_EQ_MAKE_NAME)
                  pData(GRID_DATA_E.COL_EQ_MODEL_CODE) = tmpData(GET_F109_E.COL_EQ_MODEL_CODE)
                  pData(GRID_DATA_E.COL_EQ_MODEL_NAME) = tmpData(GET_F109_E.COL_EQ_MODEL_NAME)
                  
               Case gAppType.App_Part_Type_P
                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_F109_P.COL_ORDER_DETAIL) <> "", _
                                                     tmpData(GET_F109_P.COL_ORDER_DETAIL), _
                                                     tmpData(colOrder))
               
                  pData(GRID_DATA_P.COL_F109_P_ID) = tmpData(GET_F109_P.COL_F109_P_ID)
                  pData(GRID_DATA_P.COL_F101_P_ID) = tmpData(GET_F109_P.COL_F101_P_ID)
                  pData(GRID_DATA_P.COL_UNIT_ID) = tmpData(GET_F109_P.COL_UNIT_ID)
                  pData(GRID_DATA_P.COL_ORDER_DETAIL) = tmpData(GET_F109_P.COL_ORDER_DETAIL)
                  pData(GRID_DATA_P.COL_PC_COUNTRY) = tmpData(GET_F109_P.COL_PC_COUNTRY)
                  pData(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = tmpData(GET_F109_P.COL_OFF_EQ_TYPE_CODE)
                  pData(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = tmpData(GET_F109_P.COL_OFF_EQ_TYPE_NAME)
                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = tmpData(GET_F109_P.COL_ASSET_OFF_EQ_ID)
                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = tmpData(GET_F109_P.COL_ASSET_OFF_EQ_CODE)
                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = tmpData(GET_F109_P.COL_ASSET_OFF_EQ_NAME)
                  pData(GRID_DATA_P.COL_OFF_EQ_PROPERTY) = tmpData(GET_F109_P.COL_OFF_EQ_PROPERTY)
                  pData(GRID_DATA_P.COL_OFF_EQ_MODEL) = tmpData(GET_F109_P.COL_OFF_EQ_MODEL)
            
               Case gAppType.App_Part_Type_S
                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = tmpData(colOrder)
                  
                  pData(GRID_DATA_S.COL_F109_S_ID) = tmpData(GET_F109_S.COL_F109_S_ID)
                  pData(GRID_DATA_S.COL_F101_S_ID) = tmpData(GET_F109_S.COL_F101_S_ID)
                  pData(GRID_DATA_S.COL_SERVICE_DESC) = tmpData(GET_F109_S.COL_SERVICE_DESC)
                  pData(GRID_DATA_S.COL_SERVICE_DESC_INS) = tmpData(GET_F109_S.COL_SERVICE_DESC_INS)
            End Select
   
            If Not mCArrayOrder.Add(pData) Then GoTo BEFORE_EXIT
         Next
         
         mCGridExOrder.Rebind
               
         mskFinConDate.Text = ThaiDate(f109_data.GET_FINISH_CONSIGN_DATE, , True)
         txtExpBudgetYear.Text = f109_data.GET_EXP_BUDGET_YEAR
         txtHighwayNo.Text = f109_data.GET_HIGHWAY_NO
         txtHighwayName.Text = f109_data.GET_HIGHWAY_NAME
         txtHighwayAmt.Text = Format_Number(f109_data.GET_HIGHWAY_AMT, , , True)
         txtAppMoneyNo.Text = f109_data.GET_APP_MONEY_NO
         mskAppMoneyDate.Text = ThaiDate(f109_data.GET_APP_MONEY_DATE, , True)
         txtAppMoneyAmt.Text = Format_Number(f109_data.GET_APP_MONEY_AMT, , , True)
         txtAllocateDocNo.Text = f109_data.GET_ALLOCATE_DOC_NO
         mskAllocateDocDate.Text = ThaiDate(f109_data.GET_ALLOCATE_DOC_DATE, , True)
         
         Select Case f109_data.GET_COMPOUND_FLAG
            Case FLAG_Y
               chkCompoundFlag.value = Checked
            
            Case FLAG_N
               chkCompoundFlag.value = Unchecked
         End Select
         
         cboApproveName.Text = f109_data.GET_APPROVE_NAME
         cboCreateName.Text = f109_data.GET_CREATE_NAME
         txtApprovePos.Text = f109_data.GET_APPROVE_POS
         txtCreatePos.Text = f109_data.GET_CREATE_POS
         mskApproveDate.Text = ThaiDate(f109_data.GET_APPROVE_DATE, , True)
         cboBuyerName.Text = f109_data.GET_BUYER_NAME
         cboVenderName.Text = f109_data.GET_VENDER_NAME
         txtBuyerPos.Text = f109_data.GET_BUYER_POS
         txtVenderPos.Text = f109_data.GET_VENDER_POS
         cboAttestorBuyerName.Text = f109_data.GET_ATTESTOR_BUYER_NAME
         cboAttVenderName.Text = f109_data.GET_ATTESTOR_VENDER_NAME
         txtAttestorBuyerPos.Text = f109_data.GET_ATTESTOR_BUYER_POS
         txtAttVenderPos.Text = f109_data.GET_ATTESTOR_VENDER_POS
         
         txtCreateUser.Text = f109_data.GET_CREATE_USER
         txtCreateDatetime.Text = ThaiDate(f109_data.GET_CREATE_DATETIME)
         txtUpdateUser.Text = f109_data.GET_UPDATE_USER
         txtUpdateDatetime.Text = ThaiDate(f109_data.GET_UPDATE_DATETIME)
         
         Call SetUI(SUPPLIER)
         Call SetUI(TOTAL_AMOUNT)
         Call SetUI(GRD_ORDER)
         Call SetUI(COMPOUND)
         Call SetUI(BAIL)
         Call SetUI(PAY)
         
      Case TYPE_UI.F101
         txtF101.Text = f109_data.GET_F101_NO
         Call SetUI(F101_NO_TXT)
         
      Case TYPE_UI.F101_NO_TXT
         txtF101Date.Text = ThaiDate(f109_data.GET_F101_DATE)
         txtConPeriod.Text = f109_data.GET_CONSIGN_PERIOD
         
         Select Case f109_data.GET_CONSIGN_PERIOD_TYPE
            Case gExpectDate.Working
               cboConPeriodType.Text = gExpectDate.WorkingName
            
            Case gExpectDate.NonWorking
               cboConPeriodType.Text = gExpectDate.NonWorkingName
            
            Case gExpectDate.Date
               cboConPeriodType.Text = gExpectDate.NonWorkingName
            
            Case Else
               cboConPeriodType.TextClear
         End Select
         
         Select Case f109_data.GET_VAT_TYPE
            Case gVatType.IncVat
               lblTotalVatAmt.Caption = LABEL_VAT_Y & f109_data.GET_VAT_RATE & "% จำนวน"
               lblTotalVatAmt.Top = LABEL_VAT_TOP
               
            Case gVatType.ExcVat
               lblTotalVatAmt.Caption = LABEL_VAT_E & f109_data.GET_VAT_RATE & "% จำนวน"
               lblTotalVatAmt.Top = LABEL_VAT_TOP
               
            Case gVatType.NoVat
               lblTotalVatAmt.Caption = LABEL_VAT_N
               lblTotalVatAmt.Top = LABEL_VAT_TOP + 30
               
            Case Else
               lblTotalVatAmt.Caption = LABEL_VAT
               lblTotalVatAmt.Top = LABEL_VAT_TOP
         End Select
         
         mCArrayOrder.Clear
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               ReDim pData(GRID_DATA_E.COL_COUNT) As String
               colOrder = GET_REFF101_E.COL_EQ_TYPE_NAME
            
            Case gAppType.App_Part_Type_P
               ReDim pData(GRID_DATA_P.COL_COUNT) As String
               colOrder = GET_REFF101_P.COL_ASSET_OFF_EQ_NAME
               
            Case gAppType.App_Part_Type_S
               ReDim pData(GRID_DATA_S.COL_COUNT) As String
               colOrder = GET_REFF101_S.COL_SERVICE_DESC
         End Select
         
         For i = 1 To f109_data.GET_F109_ARRAY_D.ItemCount
            If Not f109_data.GetRowDataDetail(F109_ARRAY.DETAIL_ORDER, tmpData, i) Then GoTo BEFORE_EXIT
            pData(GRID_DATA.COL_F109_ORDER_NO) = Format_Number(tmpData(GET_REFF101.COL_F101_ORDER_NO), 0)
            pData(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(GET_REFF101.COL_QUANTITY), 0)
            pData(GRID_DATA.COL_UNIT_NAME) = tmpData(GET_REFF101.COL_UNIT_NAME)
            pData(GRID_DATA.COL_PRICE) = Format_Number(tmpData(GET_REFF101.COL_PRICE))
            pData(GRID_DATA.COL_TOTAL_PRICE) = Format_Number(tmpData(GET_REFF101.COL_TOT_PRICE))
            
            Select Case gCurrAppPartType
               Case gAppType.App_Part_Type_E
                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_REFF101_E.COL_ORDER_DETAIL) <> "", _
                                                               tmpData(GET_REFF101_E.COL_ORDER_DETAIL), _
                                                               tmpData(colOrder))
                  pData(GRID_DATA_E.COL_F109_D_ID) = ""
                  pData(GRID_DATA_E.COL_F101_D_ID) = tmpData(GET_REFF101_E.COL_F101_D_ID)
                  pData(GRID_DATA_E.COL_UNIT_ID) = tmpData(GET_REFF101_E.COL_UNIT_ID)
                  pData(GRID_DATA_E.COL_ORDER_DETAIL) = tmpData(GET_REFF101_E.COL_ORDER_DETAIL)
                  pData(GRID_DATA_E.COL_PC_COUNTRY) = ""
                  pData(GRID_DATA_E.COL_ORDER_DETAIL) = tmpData(GET_REFF101_E.COL_ORDER_DETAIL)
                  pData(GRID_DATA_E.COL_EQ_TYPE_CODE) = tmpData(GET_REFF101_E.COL_EQ_TYPE_CODE)
                  pData(GRID_DATA_E.COL_EQ_TYPE_NAME) = tmpData(GET_REFF101_E.COL_EQ_TYPE_NAME)
                  pData(GRID_DATA_E.COL_EQ_MAKE_CODE) = ""
                  pData(GRID_DATA_E.COL_EQ_MAKE_NAME) = ""
                  pData(GRID_DATA_E.COL_EQ_MODEL_CODE) = ""
                  pData(GRID_DATA_E.COL_EQ_MODEL_NAME) = ""
                  
               Case gAppType.App_Part_Type_P
                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_REFF101_P.COL_ORDER_DETAIL) <> "", _
                                                               tmpData(GET_REFF101_P.COL_ORDER_DETAIL), _
                                                               tmpData(colOrder))
                  
                  pData(GRID_DATA_P.COL_F109_P_ID) = ""
                  pData(GRID_DATA_P.COL_F101_P_ID) = tmpData(GET_REFF101_P.COL_F101_P_ID)
                  pData(GRID_DATA_P.COL_UNIT_ID) = tmpData(GET_REFF101_P.COL_UNIT_ID)
                  pData(GRID_DATA_P.COL_ORDER_DETAIL) = tmpData(GET_REFF101_P.COL_ORDER_DETAIL)
                  pData(GRID_DATA_P.COL_PC_COUNTRY) = ""
                  pData(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = tmpData(GET_REFF101_P.COL_OFF_EQ_TYPE_CODE)
                  pData(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = tmpData(GET_REFF101_P.COL_OFF_EQ_TYPE_NAME)
                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = tmpData(GET_REFF101_P.COL_ASSET_OFF_EQ_ID)
                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = tmpData(GET_REFF101_P.COL_ASSET_OFF_EQ_CODE)
                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = tmpData(GET_REFF101_P.COL_ASSET_OFF_EQ_NAME)
                  pData(GRID_DATA_P.COL_OFF_EQ_PROPERTY) = ""
                  pData(GRID_DATA_P.COL_OFF_EQ_MODEL) = ""
                  
               Case gAppType.App_Part_Type_S
                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = tmpData(colOrder)
                  pData(GRID_DATA_S.COL_F109_S_ID) = ""
                  pData(GRID_DATA_S.COL_F101_S_ID) = tmpData(GET_REFF101_S.COL_F101_S_ID)
                  pData(GRID_DATA_S.COL_OFF_EQ_ID) = tmpData(GET_REFF101_S.COL_OFF_EQ_ID)
                  pData(GRID_DATA_S.COL_UNIT) = tmpData(GET_REFF101.COL_UNIT_NAME)
                  pData(GRID_DATA_S.COL_SERVICE_DESC) = tmpData(GET_REFF101_S.COL_SERVICE_DESC)
                  pData(GRID_DATA_S.COL_SERVICE_DESC_INS) = tmpData(GET_REFF101_S.COL_SERVICE_DESC_INS)
            End Select
   
            If Not mCArrayOrder.Add(pData) Then GoTo BEFORE_EXIT
         Next
         
         mCGridExOrder.Rebind
         
         Call SetUI(SUPPLIER)
         Call SetUI(TOTAL_AMOUNT)
         Call SetUI(GRD_ORDER)
         
      Case TYPE_UI.SUPPLIER
         txtSupplierCode.Text = f109_data.GET_SUPPLIER_CODE
         Call SetUI(SUPPLIER_NO_TXT)
         
      Case TYPE_UI.SUPPLIER_NO_TXT
         txtSupplierName.Text = f109_data.GET_SUPPLIER_NAME
         
      Case TYPE_UI.TOTAL_AMOUNT
         txtTotalAmt.Text = IIf(f109_data.GET_TOTAL_AMT <> "", Format_Number(f109_data.GET_TOTAL_AMT), "")
         txtTotalVatAmt.Text = IIf(f109_data.GET_TOTAL_AMT_VAT <> "", Format_Number(f109_data.GET_TOTAL_AMT_VAT), "")
         
      Case TYPE_UI.ADVANCE_AMOUNT
         txtAdvanceAmt.Text = IIf(f109_data.GET_ADVANCE_AMT <> "", Format_Number(f109_data.GET_ADVANCE_AMT), "")
         txtRemainAdvance.Text = IIf(f109_data.GET_ADVANCE_AMT_REMAIN <> "", Format_Number(f109_data.GET_ADVANCE_AMT_REMAIN), "")
      
      Case TYPE_UI.CHEQUE_AMOUNT
         txtChequeAmt.Text = IIf(f109_data.GET_CHEQUE_AMT <> "", Format_Number(f109_data.GET_CHEQUE_AMT), "")
         
      Case TYPE_UI.INSUR_AMOUNT
         txtInsurAmt.Text = IIf(f109_data.GET_INSUR_AMT <> "", Format_Number(f109_data.GET_INSUR_AMT), "")
         
      Case TYPE_UI.EQUIP_MAKE
         txtEqMakeCode.Text = f109_data.GET_EQ_MAKE_CODE
         Call SetUI(EQUIP_MAKE_NO_TXT)
         
      Case TYPE_UI.EQUIP_MAKE_NO_TXT
         txtEqMakeName.Text = f109_data.GET_EQ_MAKE_NAME
         
      Case TYPE_UI.EQUIP_MODEL
         txtEqModelCode.Text = f109_data.GET_EQ_MODEL_CODE
         Call SetUI(EQUIP_MODEL_NO_TXT)
         
      Case TYPE_UI.EQUIP_MODEL_NO_TXT
         txtEqModelName.Text = f109_data.GET_EQ_MODEL_NAME
         
      Case TYPE_UI.GRD_ORDER
         If grdOrder.row < 1 Or _
            grdOrder.row > mCArrayOrder.ItemCount Or _
            mCArrayOrder.ItemCount = 0 Then
            blnNoData = True
         End If
         
         Dim rowSelect As Integer
         rowSelect = grdOrder.row
         
         txtQuantity.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA.COL_QUANTITY))
         txtUnitName.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA.COL_UNIT_NAME))
         txtPrice.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA.COL_PRICE))
         txtTotalPrice.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA.COL_TOTAL_PRICE))
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               txtOrderDetail.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA_E.COL_ORDER_DETAIL))
               txtEqTypeCode.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_E.COL_EQ_TYPE_CODE))
               txtEqTypeName.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_E.COL_EQ_TYPE_NAME))
               txtEqMakeCode.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_E.COL_EQ_MAKE_CODE))
               txtEqMakeName.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_E.COL_EQ_MAKE_NAME))
               txtEqModelCode.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_E.COL_EQ_MODEL_CODE))
               txtEqModelName.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_E.COL_EQ_MODEL_NAME))
               txtCountry.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA_E.COL_PC_COUNTRY))
               
            Case gAppType.App_Part_Type_P
               txtOrderDetail.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA_P.COL_ORDER_DETAIL))
               txtOffEqTypeCode.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_P.COL_OFF_EQ_TYPE_CODE))
               txtOffEqTypeName.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_P.COL_OFF_EQ_TYPE_NAME))
               txtAssetOffEqCode.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_P.COL_ASSET_OFF_EQ_CODE))
               txtAssetOffEqName.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_P.COL_ASSET_OFF_EQ_NAME))
               txtOffEqProperty.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_P.COL_OFF_EQ_PROPERTY))
               txtOffEqModel.Text = IIf(blnNoData, "", mCArrayOrder.data(grdOrder.row, GRID_DATA_P.COL_OFF_EQ_MODEL))
               txtCountry.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA_P.COL_PC_COUNTRY))
         
            Case gAppType.App_Part_Type_S
               txtOrderDetail.Text = IIf(blnNoData, "", mCArrayOrder.data(rowSelect, GRID_DATA_S.COL_SERVICE_DESC))
         End Select
         
      Case TYPE_UI.GRD_PAY
         If grdPay.row < 1 Or _
            grdPay.row > mCArrayPay.ItemCount Or _
            mCArrayPay.ItemCount = 0 Then
            blnNoData = True
         End If
      
         txtPeriodNo.Text = IIf(blnNoData, "", mCArrayPay.data(grdPay.row, GRID_DATA_PAY.COL_PERIOD_NO))
         txtMinusInsurAmt.Text = IIf(blnNoData, "", mCArrayPay.data(grdPay.row, GRID_DATA_PAY.COL_MINUS_INSUR_AMT))
         txtPeriodAmt.Text = IIf(blnNoData, "", mCArrayPay.data(grdPay.row, GRID_DATA_PAY.COL_PERIOD_AMT))
         txtTotalPeriodAmt.Text = IIf(blnNoData, "", mCArrayPay.data(grdPay.row, GRID_DATA_PAY.COL_TOTAL_AMT))
      
      Case TYPE_UI.COMPOUND
         txtCompoundYearFr.Text = f109_data.GET_COMPOUND_YEAR_FROM
         txtCompoundYearTo.Text = f109_data.GET_COMPOUND_YEAR_TO
         txtApprCompoundNo.Text = f109_data.GET_APPR_COMPOUND_NO
         mskApprCompoundDate.Text = ThaiDate(f109_data.GET_APPR_COMPOUND_DATE, , True)
         txtApprCompoundAmt.Text = Format_Number(f109_data.GET_APPR_COMPOUND_AMT, , , True)
         
      Case TYPE_UI.BAIL
         txtBailPercent.Text = f109_data.GET_BAIL_PERCENT
         txtFinePercent.Text = f109_data.GET_FINE_PERCENT
         txtFinePerday.Text = Format_Number(f109_data.GET_FINE_PERDAY, , , True)
         txtFineDesc.Text = f109_data.GET_FINE_DESC
         
         Dim blnBailC As Boolean
         Dim blnBailB As Boolean
         Dim blnBailT As Boolean
         Dim blnBailO As Boolean
         
         Select Case f109_data.GET_BAIL_TYPE
            Case "C"
               blnBailC = True
               
            Case "B"
               blnBailB = True
               
            Case "T"
               blnBailT = True
               
            Case "O"
               blnBailO = True
         End Select
         
         optBailTypeC.value = blnBailC
         optBailTypeB.value = blnBailB
         optBailTypeT.value = blnBailT
         optBailTypeO.value = blnBailO
         
         Call SetUI(BAIL_AMOUNT)
         Call SetUI(BAIL_C)
         Call SetUI(BAIL_B)
         Call SetUI(BAIL_T)
         Call SetUI(BAIL_O)
      
      Case TYPE_UI.BAIL_AMOUNT
         txtBailAmt.Text = Format_Number(f109_data.GET_BAIL_AMT, , , True)
         
      Case TYPE_UI.BAIL_C
         txtCashDesc.Text = f109_data.GET_CASH_DESC
         
      Case TYPE_UI.BAIL_T
         cboBankName.Text = f109_data.GET_BANK_NAME
         txtChequeNo.Text = f109_data.GET_CHEQUE_NO
         mskChequeDate.Text = ThaiDate(f109_data.GET_CHEQUE_DATE, , True)
         
         Call SetUI(CHEQUE_AMOUNT)
         
      Case TYPE_UI.BAIL_B
         cboBailBankName.Text = f109_data.GET_BAIL_BANK_NAME
         txtBailBbBranch.Text = f109_data.GET_BAIL_BB_BRANCH
         txtBailBbName.Text = f109_data.GET_BAIL_BB_NAME
         mskBailBbNo.Text = IIf(Len(f109_data.GET_BAIL_BB_NO) = 10, Format_BookBankNo(f109_data.GET_BAIL_BB_NO), gConstAccount)
         mskBailBbDate.Text = ThaiDate(f109_data.GET_BAIL_BB_DATE, , True)
         
      Case TYPE_UI.BAIL_O
         txtBailOtherDesc.Text = f109_data.GET_BAIL_OTHER_DESC
      
      Case TYPE_UI.PAY
         txtInsurPercent.Text = f109_data.GET_INSUR_PERCENT
         Call SetUI(INSUR_AMOUNT)
         Call SetUI(PAY_FULL)
         Call SetUI(PAY_PERD)
      
      Case TYPE_UI.PAY_FULL
         Dim blnPayTypeFull As Boolean
         Dim blnPayTypeA As Boolean
         Dim blnPayTypeT As Boolean
         Dim blnPayTypeO As Boolean
         
         If f109_data.GET_PAY_TYPE = gF109Pay.Full Then
            blnPayTypeFull = True
            
            Select Case f109_data.GET_CASH_TYPE
               Case gF109Cash.Advance
                  blnPayTypeA = True

               Case gF109Cash.Transfer
                  blnPayTypeT = True

               Case gF109Cash.Other
                  blnPayTypeO = True
            End Select
         End If
         
         optPayTypeFull.value = blnPayTypeFull
         optPayTypeA.value = blnPayTypeA
         optPayTypeT.value = blnPayTypeT
         optPayTypeO.value = blnPayTypeO
         
         Call SetUI(PAY_A)
         Call SetUI(PAY_T)
         Call SetUI(PAY_O)
         
      Case TYPE_UI.PAY_PERD
         Dim blnPayTypePeriod As Boolean
         
         mCArrayPay.Clear
         
         If f109_data.GET_PAY_TYPE = gF109Pay.Period Then
            blnPayTypePeriod = True
            
            ReDim pData(GRID_DATA_PAY.COL_COUNT) As String
            
            For i = 1 To f109_data.GET_F109_ARRAY_N.ItemCount
               If Not f109_data.GetRowDataDetail(F109_ARRAY.DETAIL_PAY, tmpData, i) Then GoTo BEFORE_EXIT
               pData(GRID_DATA_PAY.COL_PERIOD_NO) = Format_Number(tmpData(GET_F109_N.COL_PERIOD_NO), 0)
               pData(GRID_DATA_PAY.COL_PERIOD_AMT) = Format_Number(tmpData(GET_F109_N.COL_PERIOD_AMT))
               pData(GRID_DATA_PAY.COL_MINUS_INSUR_AMT) = Format_Number(tmpData(GET_F109_N.COL_MINUS_INSUR_AMT))
               pData(GRID_DATA_PAY.COL_TOTAL_AMT) = Format_Number(tmpData(GET_F109_N.COL_TOTAL_AMT))
               pData(GRID_DATA_PAY.COL_PERIOD_ID) = tmpData(GET_F109_N.COL_PERIOD_ID)
      
               If Not mCArrayPay.Add(pData) Then GoTo BEFORE_EXIT
            Next
         End If
         
         optPayTypePeriod.value = blnPayTypePeriod
         mCGridExPay.Rebind
         
         Call SetUI(GRD_PAY)
   
      Case TYPE_UI.PAY_A
         txtAdvancePercent.Text = f109_data.GET_ADVANCE_PERCENT
         txtAdvancePeriod.Text = Format_Number(f109_data.GET_ADVANCE_PERIOD, 0, , True)
         Call SetUI(ADVANCE_AMOUNT)
         
      Case TYPE_UI.PAY_T
         cboCashBankName.Text = f109_data.GET_CASH_BANK_NAME
         txtBranchName.Text = f109_data.GET_BRANCH_NAME
         txtCashBbName.Text = f109_data.GET_CASH_BB_NAME
         mskCashBbNo.Text = IIf(Len(f109_data.GET_CASH_BB_NO) = 10, Format_BookBankNo(f109_data.GET_CASH_BB_NO), gConstAccount)
         
      Case TYPE_UI.PAY_O
         txtOtherDesc.Text = f109_data.GET_OTHER_DESC
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pData() As String
   Dim nData() As String
   
   f109_data.SET_F109_NO = txtF109.Text
   f109_data.SET_START_BARGAIN_DATE = DateDMY2YMD(mskStartDate.Text)
   f109_data.SET_END_BARGAIN_DATE = DateDMY2YMD(mskEndDate.Text)
   f109_data.SET_F109_DATE = DateDMY2YMD(mskF109Date.Text)
   f109_data.SET_CONSIGN_LOC = txtConLoc.Text
   f109_data.SET_CONSIGN_PERIOD = txtConPeriod.Text
   f109_data.SET_CONSIGN_PERIOD_TYPE = cboConPeriodType.ValueStr
   f109_data.SET_FINISH_CONSIGN_DATE = DateDMY2YMD(mskFinConDate.Text)
   f109_data.SET_TOTAL_AMT = UnFormat_Number(txtTotalAmt.Text)
   f109_data.SET_TOTAL_AMT_VAT = UnFormat_Number(txtTotalVatAmt.Text)
   f109_data.SET_EXP_BUDGET_YEAR = txtExpBudgetYear.Text
   f109_data.SET_HIGHWAY_NO = txtHighwayNo.Text
   f109_data.SET_HIGHWAY_NAME = txtHighwayName.Text
   f109_data.SET_HIGHWAY_AMT = IIf(txtHighwayAmt.Text <> "", UnFormat_Number(txtHighwayAmt.Text), "")
   f109_data.SET_APP_MONEY_NO = txtAppMoneyNo.Text
   f109_data.SET_APP_MONEY_DATE = DateDMY2YMD(mskAppMoneyDate.Text)
   f109_data.SET_APP_MONEY_AMT = IIf(txtAppMoneyAmt.Text <> "", UnFormat_Number(txtAppMoneyAmt.Text), "")
   f109_data.SET_ALLOCATE_DOC_NO = txtAllocateDocNo.Text
   f109_data.SET_ALLOCATE_DOC_DATE = DateDMY2YMD(mskAllocateDocDate.Text)
   f109_data.SET_COMPOUND_FLAG = IIf(CBool(chkCompoundFlag.value), FLAG_Y, FLAG_N)
   f109_data.SET_COMPOUND_YEAR_FROM = txtCompoundYearFr.Text
   f109_data.SET_COMPOUND_YEAR_TO = txtCompoundYearTo.Text
   f109_data.SET_APPR_COMPOUND_NO = txtApprCompoundNo.Text
   f109_data.SET_APPR_COMPOUND_DATE = DateDMY2YMD(mskApprCompoundDate.Text)
   f109_data.SET_APPR_COMPOUND_AMT = IIf(txtApprCompoundAmt.Text <> "", UnFormat_Number(txtApprCompoundAmt.Text), "")

   f109_data.SET_BAIL_PERCENT = txtBailPercent.Text
   f109_data.SET_BAIL_AMT = IIf(txtBailAmt.Text <> "", UnFormat_Number(txtBailAmt.Text), "")
   f109_data.SET_CASH_DESC = txtCashDesc.Text
   f109_data.SET_BANK_NAME = cboBankName.Text
   f109_data.SET_CHEQUE_NO = txtChequeNo.Text
   f109_data.SET_CHEQUE_DATE = DateDMY2YMD(mskChequeDate.Text)
   f109_data.SET_CHEQUE_AMT = IIf(txtChequeAmt.Text <> "", UnFormat_Number(txtChequeAmt.Text), "")
   f109_data.SET_BAIL_BANK_NAME = cboBailBankName.Text
   f109_data.SET_BAIL_BB_NAME = txtBailBbName.Text
   f109_data.SET_BAIL_BB_NO = Unformat_BookBankNo(mskBailBbNo.Text)
   f109_data.SET_BAIL_BB_BRANCH = txtBailBbBranch.Text
   f109_data.SET_BAIL_BB_DATE = DateDMY2YMD(mskBailBbDate.Text)
   f109_data.SET_BAIL_OTHER_DESC = txtBailOtherDesc.Text
   f109_data.SET_FINE_PERCENT = txtFinePercent.Text
   f109_data.SET_FINE_PERDAY = IIf(txtFinePerday.Text <> "", UnFormat_Number(txtFinePerday.Text), "")
   f109_data.SET_FINE_DESC = txtFineDesc.Text
   
   f109_data.SET_INSUR_PERCENT = txtInsurPercent.Text
   f109_data.SET_INSUR_AMT = IIf(txtInsurAmt.Text <> "", UnFormat_Number(txtInsurAmt.Text), "")
   
   f109_data.SET_PAY_PERIOD = mCArrayPay.ItemCount
   f109_data.SET_ADVANCE_PERCENT = txtAdvancePercent.Text
   f109_data.SET_ADVANCE_AMT = IIf(txtAdvanceAmt.Text <> "", UnFormat_Number(txtAdvanceAmt.Text), "")
   f109_data.SET_ADVANCE_PERIOD = UnFormat_Number(txtAdvancePeriod.Text, 0)
   f109_data.SET_OTHER_DESC = txtOtherDesc.Text
   f109_data.SET_CASH_BANK_NAME = cboCashBankName.Text
   f109_data.SET_BRANCH_NAME = txtBranchName.Text
   f109_data.SET_CASH_BB_NAME = txtCashBbName.Text
   f109_data.SET_CASH_BB_NO = Unformat_BookBankNo(mskCashBbNo.Text)
   f109_data.SET_APPROVE_NAME = cboApproveName.Text
   f109_data.SET_APPROVE_POS = txtApprovePos.Text
   f109_data.SET_APPROVE_DATE = DateDMY2YMD(mskApproveDate.Text)
   f109_data.SET_CREATE_NAME = cboCreateName.Text
   f109_data.SET_CREATE_POS = txtCreatePos.Text
   f109_data.SET_BUYER_NAME = cboBuyerName.Text
   f109_data.SET_BUYER_POS = txtBuyerPos.Text
   f109_data.SET_ATTESTOR_BUYER_NAME = cboAttestorBuyerName.Text
   f109_data.SET_ATTESTOR_BUYER_POS = txtAttestorBuyerPos.Text
   f109_data.SET_VENDER_NAME = cboVenderName.Text
   f109_data.SET_VENDER_POS = txtVenderPos.Text
   f109_data.SET_ATTESTOR_VENDER_NAME = cboAttVenderName.Text
   f109_data.SET_ATTESTOR_VENDER_POS = txtAttVenderPos.Text
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         ReDim pData(GRID_DATA_E.COL_COUNT)
         
      Case gAppType.App_Part_Type_P
         ReDim pData(GRID_DATA_P.COL_COUNT)
      
      Case gAppType.App_Part_Type_S
         ReDim pData(GRID_DATA_S.COL_COUNT)
   End Select
   
   For i = 1 To mCArrayOrder.ItemCount
      pData(GRID_DATA.COL_F109_ORDER_NO) = pData(GRID_DATA.COL_F109_ORDER_NO) & _
      UnFormat_Number(mCArrayOrder.data(i, GRID_DATA.COL_F109_ORDER_NO), 0) & "|"
      
      pData(GRID_DATA.COL_QUANTITY) = pData(GRID_DATA.COL_QUANTITY) & _
      UnFormat_Number(mCArrayOrder.data(i, GRID_DATA.COL_QUANTITY), 0) & "|"
      
      pData(GRID_DATA.COL_PRICE) = pData(GRID_DATA.COL_PRICE) & _
      UnFormat_Number(mCArrayOrder.data(i, GRID_DATA.COL_PRICE)) & "|"
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            pData(GRID_DATA_E.COL_F109_D_ID) = pData(GRID_DATA_E.COL_F109_D_ID) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_F109_D_ID) & "|"
         
            pData(GRID_DATA_E.COL_F101_D_ID) = pData(GRID_DATA_E.COL_F101_D_ID) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_F101_D_ID) & "|"
            
            pData(GRID_DATA_E.COL_UNIT_ID) = pData(GRID_DATA_E.COL_UNIT_ID) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_UNIT_ID) & "|"
            
            pData(GRID_DATA_E.COL_ORDER_DETAIL) = pData(GRID_DATA_E.COL_ORDER_DETAIL) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_ORDER_DETAIL) & "|"
            
            pData(GRID_DATA_E.COL_PC_COUNTRY) = pData(GRID_DATA_E.COL_PC_COUNTRY) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_PC_COUNTRY) & "|"
         
            pData(GRID_DATA_E.COL_EQ_TYPE_CODE) = pData(GRID_DATA_E.COL_EQ_TYPE_CODE) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_EQ_TYPE_CODE) & "|"
            
            pData(GRID_DATA_E.COL_EQ_MAKE_CODE) = pData(GRID_DATA_E.COL_EQ_MAKE_CODE) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_EQ_MAKE_CODE) & "|"
            
            pData(GRID_DATA_E.COL_EQ_MODEL_CODE) = pData(GRID_DATA_E.COL_EQ_MODEL_CODE) & _
            mCArrayOrder.data(i, GRID_DATA_E.COL_EQ_MODEL_CODE) & "|"
         
         Case gAppType.App_Part_Type_P
            pData(GRID_DATA_P.COL_F109_P_ID) = pData(GRID_DATA_P.COL_F109_P_ID) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_F109_P_ID) & "|"
         
            pData(GRID_DATA_P.COL_F101_P_ID) = pData(GRID_DATA_P.COL_F101_P_ID) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_F101_P_ID) & "|"
            
            pData(GRID_DATA_P.COL_UNIT_ID) = pData(GRID_DATA_P.COL_UNIT_ID) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_UNIT_ID) & "|"
            
            pData(GRID_DATA_P.COL_ORDER_DETAIL) = pData(GRID_DATA_P.COL_ORDER_DETAIL) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_ORDER_DETAIL) & "|"
            
            pData(GRID_DATA_P.COL_PC_COUNTRY) = pData(GRID_DATA_P.COL_PC_COUNTRY) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_PC_COUNTRY) & "|"
            
            pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_ASSET_OFF_EQ_ID) & "|"
            
            pData(GRID_DATA_P.COL_OFF_EQ_PROPERTY) = pData(GRID_DATA_P.COL_OFF_EQ_PROPERTY) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_OFF_EQ_PROPERTY) & "|"
            
            pData(GRID_DATA_P.COL_OFF_EQ_MODEL) = pData(GRID_DATA_P.COL_OFF_EQ_MODEL) & _
            mCArrayOrder.data(i, GRID_DATA_P.COL_OFF_EQ_MODEL) & "|"
            
         Case gAppType.App_Part_Type_S
            pData(GRID_DATA_S.COL_F109_S_ID) = pData(GRID_DATA_S.COL_F109_S_ID) & _
            mCArrayOrder.data(i, GRID_DATA_S.COL_F109_S_ID) & "|"
         
            pData(GRID_DATA_S.COL_F101_S_ID) = pData(GRID_DATA_S.COL_F101_S_ID) & _
            mCArrayOrder.data(i, GRID_DATA_S.COL_F101_S_ID) & "|"
            
            pData(GRID_DATA_S.COL_UNIT) = pData(GRID_DATA_S.COL_UNIT) & _
            mCArrayOrder.data(i, GRID_DATA_S.COL_UNIT) & "|"
            
            pData(GRID_DATA_S.COL_OFF_EQ_ID) = pData(GRID_DATA_S.COL_OFF_EQ_ID) & _
            mCArrayOrder.data(i, GRID_DATA_S.COL_OFF_EQ_ID) & "|"
            
            pData(GRID_DATA_S.COL_SERVICE_DESC_INS) = pData(GRID_DATA_S.COL_SERVICE_DESC_INS) & _
            mCArrayOrder.data(i, GRID_DATA_S.COL_SERVICE_DESC_INS) & "|"
      End Select
   Next
   
   ReDim nData(GRID_DATA_PAY.COL_COUNT) As String
   
   For i = 1 To mCArrayPay.ItemCount
      nData(GRID_DATA_PAY.COL_PERIOD_NO) = nData(GRID_DATA_PAY.COL_PERIOD_NO) & _
      UnFormat_Number(mCArrayPay.data(i, GRID_DATA_PAY.COL_PERIOD_NO), 0) & "|"
      
      nData(GRID_DATA_PAY.COL_PERIOD_AMT) = nData(GRID_DATA_PAY.COL_PERIOD_AMT) & _
      UnFormat_Number(mCArrayPay.data(i, GRID_DATA_PAY.COL_PERIOD_AMT)) & "|"
      
      nData(GRID_DATA_PAY.COL_MINUS_INSUR_AMT) = nData(GRID_DATA_PAY.COL_MINUS_INSUR_AMT) & _
      UnFormat_Number(mCArrayPay.data(i, GRID_DATA_PAY.COL_MINUS_INSUR_AMT)) & "|"
      
      nData(GRID_DATA_PAY.COL_TOTAL_AMT) = nData(GRID_DATA_PAY.COL_TOTAL_AMT) & _
      UnFormat_Number(mCArrayPay.data(i, GRID_DATA_PAY.COL_TOTAL_AMT)) & "|"
   Next
   
   f109_data.SET_REC_COUNT_D = mCArrayOrder.ItemCount
   f109_data.SET_F109_ORDER_NO = pData(GRID_DATA.COL_F109_ORDER_NO)
   f109_data.SET_QUANTITY = pData(GRID_DATA.COL_QUANTITY)
   f109_data.SET_PRICE = pData(GRID_DATA.COL_PRICE)
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         f109_data.SET_F109_D_ID = pData(GRID_DATA_E.COL_F109_D_ID)
         f109_data.SET_F101_D_ID = pData(GRID_DATA_E.COL_F101_D_ID)
         f109_data.SET_ORDER_DETAIL = pData(GRID_DATA_E.COL_ORDER_DETAIL)
         f109_data.SET_UNIT_ID = pData(GRID_DATA_E.COL_UNIT_ID)
         f109_data.SET_PC_COUNTRY = pData(GRID_DATA_E.COL_PC_COUNTRY)
         f109_data.SET_EQ_TYPE_CODE = pData(GRID_DATA_E.COL_EQ_TYPE_CODE)
         f109_data.SET_EQ_MAKE_CODE = pData(GRID_DATA_E.COL_EQ_MAKE_CODE)
         f109_data.SET_EQ_MODEL_CODE = pData(GRID_DATA_E.COL_EQ_MODEL_CODE)
         
      Case gAppType.App_Part_Type_P
         f109_data.SET_F109_D_ID = pData(GRID_DATA_P.COL_F109_P_ID)
         f109_data.SET_F101_D_ID = pData(GRID_DATA_P.COL_F101_P_ID)
         f109_data.SET_ORDER_DETAIL = pData(GRID_DATA_P.COL_ORDER_DETAIL)
         f109_data.SET_UNIT_ID = pData(GRID_DATA_P.COL_UNIT_ID)
         f109_data.SET_PC_COUNTRY = pData(GRID_DATA_P.COL_PC_COUNTRY)
         f109_data.SET_ASSET_OFF_EQ_ID = pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID)
         f109_data.SET_OFF_EQ_PROPERTY = pData(GRID_DATA_P.COL_OFF_EQ_PROPERTY)
         f109_data.SET_OFF_EQ_MODEL = pData(GRID_DATA_P.COL_OFF_EQ_MODEL)
         
      Case gAppType.App_Part_Type_S
         f109_data.SET_F109_D_ID = pData(GRID_DATA_S.COL_F109_S_ID)
         f109_data.SET_F101_D_ID = pData(GRID_DATA_S.COL_F101_S_ID)
         f109_data.SET_UNIT_NAME = pData(GRID_DATA_S.COL_UNIT)
         f109_data.SET_OFF_EQ_ID = pData(GRID_DATA_S.COL_OFF_EQ_ID)
         f109_data.SET_SERVICE_DESC_INS = pData(GRID_DATA_S.COL_SERVICE_DESC_INS)
   End Select

   f109_data.SET_REC_COUNT_N = mCArrayPay.ItemCount
   f109_data.SET_PERIOD_NO = nData(GRID_DATA_PAY.COL_PERIOD_NO)
   f109_data.SET_PERIOD_AMT = nData(GRID_DATA_PAY.COL_PERIOD_AMT)
   f109_data.SET_MINUS_INSUR_AMT = nData(GRID_DATA_PAY.COL_MINUS_INSUR_AMT)
   f109_data.SET_TOTAL_AMT_N = nData(GRID_DATA_PAY.COL_TOTAL_AMT)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub AfterClickOptBail(ByVal bailType As String)
On Error GoTo ErrHandle
   
   Dim clearBail1 As TYPE_UI
   Dim clearBail2 As TYPE_UI
   Dim clearBail3 As TYPE_UI
   
   Select Case bailType
      Case optBailTypeB.name
         f109_data.SET_BAIL_TYPE = gF109Bail.Book
         clearBail1 = BAIL_C
         clearBail2 = BAIL_T
         clearBail3 = BAIL_O
         
      Case optBailTypeC.name
         f109_data.SET_BAIL_TYPE = gF109Bail.Cash
         clearBail1 = BAIL_B
         clearBail2 = BAIL_T
         clearBail3 = BAIL_O
         
      Case optBailTypeT.name
         f109_data.SET_BAIL_TYPE = gF109Bail.Cheque
         f109_data.SET_CHEQUE_AMT = f109_data.GET_BAIL_AMT
         clearBail1 = BAIL_B
         clearBail2 = BAIL_C
         clearBail3 = BAIL_O
         
         Call SetUI(CHEQUE_AMOUNT)
         
      Case optBailTypeO.name
         f109_data.SET_BAIL_TYPE = gF109Bail.Other
         clearBail1 = BAIL_B
         clearBail2 = BAIL_C
         clearBail3 = BAIL_T
   End Select
   
   Call ClearUI(clearBail1)
   Call ClearUI(clearBail2)
   Call ClearUI(clearBail3)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AfterClickOptBail")
   Err.Raise gErrhandler.LastErrNo, "AfterClickOptBail", gErrhandler.LastErrMsg
End Sub

Private Sub AfterClickOptPay(ByVal PayType As String)
On Error GoTo ErrHandle
   
   Dim clearPay1 As TYPE_UI
   Dim clearPay2 As TYPE_UI
   
   Select Case PayType
      Case optPayTypeA.name
         f109_data.SET_CASH_TYPE = gF109Cash.Advance
         clearPay1 = PAY_T
         clearPay2 = PAY_O
         
      Case optPayTypeT.name
         f109_data.SET_CASH_TYPE = gF109Cash.Transfer
         clearPay1 = PAY_A
         clearPay2 = PAY_O
         
      Case optPayTypeO.name
         f109_data.SET_CASH_TYPE = gF109Cash.Other
         clearPay1 = PAY_A
         clearPay2 = PAY_T
   End Select
   
   Call ClearUI(clearPay1)
   Call ClearUI(clearPay2)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AfterClickOptPay")
   Err.Raise gErrhandler.LastErrNo, "AfterClickOptPay", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateVat()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim quantity As Integer
   Dim vatRate As Integer
   
   Dim priceAmt As Double
   Dim vatAmt As Double
   
   Dim totVatAmt As Double
   Dim totAmt As Double
   
   vatRate = val(f109_data.GET_VAT_RATE)
   
   For i = 1 To mCArrayOrder.ItemCount
      quantity = mCArrayOrder.data(i, GRID_DATA.COL_QUANTITY)
      priceAmt = mCArrayOrder.data(i, GRID_DATA.COL_PRICE)
      
      Select Case f109_data.GET_VAT_TYPE
         Case gVatType.IncVat
            vatAmt = Round((priceAmt * vatRate) / (100 + vatRate), 2)
            
         Case gVatType.ExcVat
            vatAmt = Round((priceAmt * vatRate) / 100, 2)
            
         Case gVatType.ExcVat
            vatAmt = 0
      End Select
      
      totAmt = totAmt + (priceAmt * quantity)
      totVatAmt = totVatAmt + (vatAmt * quantity)
   Next
   
   f109_data.SET_TOTAL_AMT = totAmt
   f109_data.SET_TOTAL_AMT_VAT = totVatAmt
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateVat")
   Err.Raise gErrhandler.LastErrNo, "CalculateVat", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateAdvanceAmt()
On Error GoTo ErrHandle
   
   If f109_data.GET_PAY_TYPE <> gF109Pay.Full Then GoTo BEFORE_EXIT
   If f109_data.GET_CASH_TYPE <> gF109Cash.Advance Then GoTo BEFORE_EXIT
   
   Dim blnHaveF101 As Boolean
   Dim blnExcVat As Boolean
   
   Dim advAmt As String
   Dim advRemainAmt As String
   
   Dim f101Amt As Double
   Dim advPercent As Double
   
   If f109_data.GET_F101_ID <> "" Then blnHaveF101 = True
   If f109_data.GET_VAT_TYPE = gVatType.ExcVat Then blnExcVat = True
   
   If blnHaveF101 Then
      f101Amt = val(UnFormat_Number(txtTotalAmt.Text))
      
      If blnExcVat Then
         f101Amt = f101Amt + val(UnFormat_Number(txtTotalVatAmt.Text))
      End If
      
      advPercent = val(UnFormat_Number(txtAdvancePercent.Text))
      advAmt = CStr(Round(f101Amt * (advPercent / 100), 2))
      advRemainAmt = CStr(f101Amt - val(advAmt))
   End If

   f109_data.SET_ADVANCE_AMT = advAmt
   f109_data.SET_ADVANCE_AMT_REMAIN = advRemainAmt
   Call SetUI(ADVANCE_AMOUNT)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateAdvanceAmt")
   Err.Raise gErrhandler.LastErrNo, "CalculateAdvanceAmt", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateBailAmt()
On Error GoTo ErrHandle

   Dim totAmt As Double
   Dim vatAmt As Double
      
   totAmt = val(f109_data.GET_TOTAL_AMT)
   
   If f109_data.GET_VAT_TYPE = gVatType.ExcVat Then
      totAmt = totAmt + val(UnFormat_Number(txtTotalVatAmt.Text))
   End If
   
   f109_data.SET_BAIL_AMT = Format_Number(val(txtBailPercent.Text) * (totAmt / 100), , False, True)
   
   If f109_data.GET_BAIL_TYPE = gF109Bail.Cheque Then
      f109_data.SET_CHEQUE_AMT = f109_data.GET_BAIL_AMT
      Call SetUI(CHEQUE_AMOUNT)
   End If
   Call SetUI(BAIL_AMOUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateInsurAmt")
   Err.Raise gErrhandler.LastErrNo, "CalculateInsurAmt", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateInsurAmt()
On Error GoTo ErrHandle
   
   'If f109_data.GET_PAY_TYPE <> gF109Pay.Period Then GoTo BEFORE_EXIT
   
   Dim blnHaveF101 As Boolean
   Dim blnExcVat As Boolean
   
   Dim insurAmt As String
   Dim f101Amt As Double
   Dim insurPercent As Double
   
   If f109_data.GET_F101_ID <> "" Then blnHaveF101 = True
   If f109_data.GET_VAT_TYPE = gVatType.ExcVat Then blnExcVat = True
   
   If blnHaveF101 Then
      f101Amt = val(UnFormat_Number(txtTotalAmt.Text))
      
      If blnExcVat Then
         f101Amt = f101Amt + val(UnFormat_Number(txtTotalVatAmt.Text))
      End If
      
      insurPercent = val(UnFormat_Number(txtInsurPercent.Text))
      insurAmt = CStr(Round(f101Amt * (insurPercent / 100), 2))
   End If

   f109_data.SET_INSUR_AMT = insurAmt
   Call SetUI(INSUR_AMOUNT)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateInsurAmt")
   Err.Raise gErrhandler.LastErrNo, "CalculateInsurAmt", gErrhandler.LastErrMsg
End Sub

Private Sub CalculatePeriodInsurAmt()
On Error GoTo ErrHandle
   
   Dim blnHavePeriod As Boolean
   Dim blnHaveInsur As Boolean
   
   Dim minusInsurAmt As String
   Dim totalAmt As String
   Dim periodAmt As Double
   Dim insurPercent As Double
   
   If txtPeriodAmt.Text <> "" Then blnHavePeriod = True
   If txtInsurPercent.Text <> "" Then blnHaveInsur = True
   
   If blnHavePeriod Then
      periodAmt = val(UnFormat_Number(txtPeriodAmt.Text))
      
      If blnHaveInsur Then
         insurPercent = val(UnFormat_Number(txtInsurPercent.Text))
         minusInsurAmt = Format_Number(CStr(Round(periodAmt * (insurPercent / 100), 2)))
      End If
      
      totalAmt = Format_Number(CStr(periodAmt - val(UnFormat_Number(minusInsurAmt))))
   End If
   
   txtMinusInsurAmt.Text = minusInsurAmt
   txtTotalPeriodAmt.Text = totalAmt
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculatePeriodInsurAmt")
   Err.Raise gErrhandler.LastErrNo, "CalculatePeriodInsurAmt", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateGridInsurAmt()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim rowSelect As Integer
   Dim blnHaveInsur As Boolean
   Dim minusInsurAmt As String
   Dim totalAmt As String
   Dim periodAmt As Double
   Dim insurPercent As Double
   
   If txtInsurPercent.Text <> "" Then blnHaveInsur = True
   
   For i = 1 To mCArrayPay.ItemCount
      periodAmt = val(UnFormat_Number(mCArrayPay.data(i, GRID_DATA_PAY.COL_PERIOD_AMT)))
      
      If blnHaveInsur Then
         insurPercent = val(UnFormat_Number(txtInsurPercent.Text))
         minusInsurAmt = Format_Number(CStr(Round(periodAmt * (insurPercent / 100), 2)))
      End If
      
      totalAmt = Format_Number(CStr(periodAmt - val(UnFormat_Number(minusInsurAmt))))
      
      mCArrayPay.data(i, GRID_DATA_PAY.COL_MINUS_INSUR_AMT) = minusInsurAmt
      mCArrayPay.data(i, GRID_DATA_PAY.COL_TOTAL_AMT) = totalAmt
   Next
   
   rowSelect = grdPay.row
   mCGridExPay.Rebind
   grdPay.row = rowSelect
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculatePeriodInsurAmt")
   Err.Raise gErrhandler.LastErrNo, "CalculatePeriodInsurAmt", gErrhandler.LastErrMsg
End Sub

Private Sub RearrangePayPeriodNo()
On Error GoTo ErrHandle

   Dim i As Integer
   
   For i = 1 To mCArrayPay.ItemCount
      mCArrayPay.data(i, GRID_DATA_PAY.COL_PERIOD_NO) = i
   Next
   
   mCGridExPay.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RearrangePayPeriodNo")
   Err.Raise gErrhandler.LastErrNo, "RearrangePayPeriodNo", gErrhandler.LastErrMsg
End Sub

Private Sub ModifyGridOrder()
On Error GoTo ErrHandle
   
   Dim rowSelect As Integer
   
   rowSelect = grdOrder.row
   
   If rowSelect = 0 Or mCArrayOrder.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArrayOrder(rowSelect, GRID_DATA.COL_PRICE) = Format_Number(txtPrice.Text)
   mCArrayOrder(rowSelect, GRID_DATA.COL_TOTAL_PRICE) = Format_Number(txtTotalPrice.Text)
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         mCArrayOrder(rowSelect, GRID_DATA_E.COL_EQ_MAKE_CODE) = txtEqMakeCode.Text
         mCArrayOrder(rowSelect, GRID_DATA_E.COL_EQ_MAKE_NAME) = txtEqMakeName.Text
         mCArrayOrder(rowSelect, GRID_DATA_E.COL_EQ_MODEL_CODE) = txtEqModelCode.Text
         mCArrayOrder(rowSelect, GRID_DATA_E.COL_EQ_MODEL_NAME) = txtEqModelName.Text
         mCArrayOrder(rowSelect, GRID_DATA_E.COL_PC_COUNTRY) = txtCountry.Text
         
      Case gAppType.App_Part_Type_P
         mCArrayOrder(rowSelect, GRID_DATA_P.COL_OFF_EQ_PROPERTY) = txtOffEqProperty.Text
         mCArrayOrder(rowSelect, GRID_DATA_P.COL_OFF_EQ_MODEL) = txtOffEqModel.Text
         mCArrayOrder(rowSelect, GRID_DATA_P.COL_PC_COUNTRY) = txtCountry.Text
   End Select
   
   Call mCGridExOrder.RefreshRowIndex(rowSelect)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridOrder")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridOrder", gErrhandler.LastErrMsg
End Sub

Private Sub ModifyGridPay()
On Error GoTo ErrHandle
   
   Select Case PayMode
      Case Enum_ScrMode.Add
         Dim pData(GRID_DATA_PAY.COL_COUNT) As String
         
         pData(GRID_DATA_PAY.COL_PERIOD_NO) = txtPeriodNo.Text
         pData(GRID_DATA_PAY.COL_PERIOD_AMT) = txtPeriodAmt.Text
         pData(GRID_DATA_PAY.COL_MINUS_INSUR_AMT) = txtMinusInsurAmt.Text
         pData(GRID_DATA_PAY.COL_TOTAL_AMT) = txtTotalPeriodAmt.Text
         
         If Not mCArrayPay.Add(pData) Then GoTo BEFORE_EXIT
         mCGridExPay.Rebind
         grdPay.row = mCArrayPay.ItemCount
         
      Case Enum_ScrMode.edit, Enum_ScrMode.Ready
         Dim rowSelect As Integer
         rowSelect = grdPay.row
         
         mCArrayPay.data(rowSelect, GRID_DATA_PAY.COL_PERIOD_NO) = txtPeriodNo.Text
         mCArrayPay.data(rowSelect, GRID_DATA_PAY.COL_PERIOD_AMT) = txtPeriodAmt.Text
         mCArrayPay.data(rowSelect, GRID_DATA_PAY.COL_MINUS_INSUR_AMT) = txtMinusInsurAmt.Text
         mCArrayPay.data(rowSelect, GRID_DATA_PAY.COL_TOTAL_AMT) = txtTotalPeriodAmt.Text
         
         mCGridExPay.RefreshRowIndex (rowSelect)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridPay")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridPay", gErrhandler.LastErrMsg
End Sub

Private Function LstF101() As Boolean
On Error GoTo ErrHandle
   
   LstF101 = False
   
   Dim frmSrh As frmEMSSB04
   Set frmSrh = New frmEMSSB04
   
   Call Load(frmSrh)
   frmSrh.SET_BLN_F128 = True
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f109_data.SET_F101_ID = frmSrh.GET_F101_ID
   f109_data.SET_F101_NO = frmSrh.GET_F101_NO
   f109_data.SET_F101_DATE = frmSrh.GET_F101_DATE
   
   Set frmSrh = Nothing
   
   LstF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF101")
   Err.Raise gErrhandler.LastErrNo, "LstF101", gErrhandler.LastErrMsg
End Function

Private Function GetRefF101() As Boolean
On Error GoTo ErrHandle
   
   GetRefF101 = False
   
   If Not f109_service.GetRefF101(f109_data) Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim totalQuantity As Integer
   
   For i = 1 To f109_data.GET_F109_ARRAY_D.ItemCount
      totalQuantity = totalQuantity + CInt(f109_data.GET_F109_ARRAY_D.data(i, GET_REFF101.COL_QUANTITY))
   Next
   
   f109_data.SET_TOTAL_QUANTITY = CStr(totalQuantity)
   f109_data.SET_TOTAL_AMT_VAT = f109_data.GET_VAT_AMT
   f109_data.SET_CONSIGN_PERIOD = f109_data.GET_EXPECT_DATE
   f109_data.SET_CONSIGN_PERIOD_TYPE = f109_data.GET_EXPECT_DATE_TYPE
   
   GetRefF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF101")
   Err.Raise gErrhandler.LastErrNo, "GetRefF101", gErrhandler.LastErrMsg
End Function

Private Function LstEqMake() As Boolean
On Error GoTo ErrHandle
   
   LstEqMake = False
   
   Dim frmSrh As frmEMSS130
   Set frmSrh = New frmEMSS130
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If frmSrh.SelectCancel Then GoTo BEFORE_EXIT
   f109_data.SET_EQ_MAKE_CODE = frmSrh.gBrandId
   f109_data.SET_EQ_MAKE_NAME = frmSrh.gBrandName
   
   Set frmSrh = Nothing
   
   LstEqMake = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstEqMake")
   Err.Raise gErrhandler.LastErrNo, "LstEqMake", gErrhandler.LastErrMsg
End Function

Private Function LstSupplier() As Boolean
On Error GoTo ErrHandle
   
   LstSupplier = False
   
   Dim frmSrh As frmACCL005
   Set frmSrh = New frmACCL005
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.P_SELECTED Then GoTo BEFORE_EXIT
   f109_data.SET_SUPPLIER_CODE = frmSrh.P_SUPPLIER_CODE
   
   LstSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstSupplier")
   Err.Raise gErrhandler.LastErrNo, "LstSupplier", gErrhandler.LastErrMsg
End Function

Private Function GetSupplier() As Boolean
On Error GoTo ErrHandle
   
   GetSupplier = False

   If Not f109_service.GetSupplier(f109_data) Then GoTo BEFORE_EXIT
   
   GetSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Private Function GetEqMake(ByVal eq_make_code As String) As Boolean
On Error GoTo ErrHandle
   
   GetEqMake = False
   
   If Not f109_service.GetEquipMake(eq_make_code, f109_data) Then GoTo BEFORE_EXIT
   
   GetEqMake = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEqMake")
   Err.Raise gErrhandler.LastErrNo, "GetEqMake", gErrhandler.LastErrMsg
End Function

Private Function LstEqModel() As Boolean
On Error GoTo ErrHandle
   
   LstEqModel = False
   
   Dim frmSrh As frmEMSS135
   Set frmSrh = New frmEMSS135
   
   frmSrh.eq_make_code = f109_data.GET_EQ_MAKE_CODE
   frmSrh.EQ_MAKE_NAME = f109_data.GET_EQ_MAKE_NAME
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If frmSrh.SelectCancel Then GoTo BEFORE_EXIT
   f109_data.SET_EQ_MODEL_CODE = frmSrh.eq_model_code
   f109_data.SET_EQ_MODEL_NAME = frmSrh.EQ_MODEL_NAME
                                                                                                                                                                                                
   Set frmSrh = Nothing
   
   LstEqModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstEqModel")
   Err.Raise gErrhandler.LastErrNo, "LstEqModel", gErrhandler.LastErrMsg
End Function

Private Function GetEqModel(ByVal eq_make_code As String, eq_model_code As String) As Boolean
On Error GoTo ErrHandle
   
   GetEqModel = False
   
   If Not f109_service.GetEquipModel(eq_make_code, eq_model_code, f109_data) Then GoTo BEFORE_EXIT
   
   GetEqModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEqModel")
   Err.Raise gErrhandler.LastErrNo, "GetEqModel", gErrhandler.LastErrMsg
End Function

Private Function LstF109() As Boolean
On Error GoTo ErrHandle
   
   LstF109 = False
   
   Dim frmSrh As frmEMSSB12
   Set frmSrh = New frmEMSSB12
   
   Call Load(frmSrh)
   
   frmSrh.SET_BLN_F109 = True
   
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f109_data.SET_F109_NO = frmSrh.GET_F109_NO
   
   LstF109 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF109")
   Err.Raise gErrhandler.LastErrNo, "LstF109", gErrhandler.LastErrMsg
End Function

Private Function GetF109() As Boolean
On Error GoTo ErrHandle
   
   GetF109 = False
   
   If Not f109_service.GetF109(f109_data) Then GoTo BEFORE_EXIT
   
   last_f109_no = f109_data.GET_F109_NO
   
   GetF109 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF109")
   Err.Raise gErrhandler.LastErrNo, "GetF109", gErrhandler.LastErrMsg
End Function

Private Function DeleteF109() As Boolean
On Error GoTo ErrHandle
    
   DeleteF109 = False
    
   If Not f109_service.DelF109(f109_data) Then GoTo BEFORE_EXIT

   DeleteF109 = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF109")
   Err.Raise gErrhandler.LastErrNo, "DeleteF109", gErrhandler.LastErrMsg
End Function

Private Function SaveF109() As Boolean
On Error GoTo ErrHandle
    
    SaveF109 = False
        
        Select Case FormMode
            Case Enum_ScrMode.Add
                If Not f109_service.InsF109(f109_data) Then GoTo BEFORE_EXIT
            
            Case Enum_ScrMode.edit
                If Not f109_service.UpdF109(f109_data) Then GoTo BEFORE_EXIT
        End Select

    SaveF109 = True
    
BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SaveF109")
    Err.Raise gErrhandler.LastErrNo, "SaveF109", gErrhandler.LastErrMsg
End Function

Private Function ValidateOrder() As Boolean
On Error GoTo ErrHandle
   
   ValidateOrder = False
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, True) Then
            Call SetFocusControl(txtEqMakeCode)
            GoTo BEFORE_EXIT
         End If
         
         If txtEqMakeName.Text = "" Then
            Call MsgBox(GetMsg(Missing_Data, lblEqMake.Caption) _
                              , vbExclamation _
                              , MSG_TITLE_EXCLAMATION)
            Call SetFocusControl(txtEqMakeName)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtEqModelCode.Text, lblEqModel.Caption, 1, txtEqModelCode.maxLength, True, True) Then
            Call SetFocusControl(txtEqModelCode)
            GoTo BEFORE_EXIT
         End If
         
         If txtEqMakeName.Text = "" Then
            Call MsgBox(GetMsg(Missing_Data, lblEqModel.Caption) _
                              , vbExclamation _
                              , MSG_TITLE_EXCLAMATION)
            Call SetFocusControl(txtEqMakeName)
            GoTo BEFORE_EXIT
         End If
   End Select
   
   If Not AccValidate_Number(txtPrice.Text, lblPrice.Caption, True, True) Then
      Call SetFocusControl(txtPrice)
      GoTo BEFORE_EXIT
   End If

   ValidateOrder = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrder")
   Err.Raise gErrhandler.LastErrNo, "ValidateOrder", gErrhandler.LastErrMsg
End Function

Private Function ValidatePay() As Boolean
On Error GoTo ErrHandle
   
   ValidatePay = False
   
   If Not AccValidate_Number(txtPeriodAmt.Text, lblPeriodAmt.Caption, True, True) Then
      Call SetFocusControl(txtPeriodAmt)
      GoTo BEFORE_EXIT
   End If
   
   Dim i As Integer
   Dim totalAmt As Double
   Dim totalPeriodAmt As Double
   
   totalAmt = val(UnFormat_Number(txtTotalAmt.Text))
   
   If f109_data.GET_VAT_TYPE = gVatType.ExcVat Then
      totalAmt = totalAmt + val(UnFormat_Number(txtTotalVatAmt.Text))
   End If
   
   If mCArrayPay.ItemCount > 0 Then
      For i = 1 To mCArrayPay.ItemCount
         totalPeriodAmt = totalPeriodAmt + val(UnFormat_Number(mCArrayPay.data(i, GRID_DATA_PAY.COL_PERIOD_AMT)))
      Next
   End If
   
   If Not AccValidate_Number_FromTo(UnFormat_Number(txtPeriodAmt.Text), CStr(totalAmt), lblPeriodAmt.Caption, "ราคารวมของสัญญา") Then
      Call SetFocusControl(txtPeriodAmt)
      GoTo BEFORE_EXIT
   End If
   
   Select Case PayMode
      Case Enum_ScrMode.Add
         totalPeriodAmt = totalPeriodAmt + val(UnFormat_Number(txtPeriodAmt.Text))
         
      Case Enum_ScrMode.edit, Enum_ScrMode.Ready
         Dim rowSelect As Integer
         rowSelect = grdPay.row
         
         If rowSelect = 0 Then GoTo BEFORE_EXIT
         
         totalPeriodAmt = totalPeriodAmt - val(UnFormat_Number(mCArrayPay.data(rowSelect, GRID_DATA_PAY.COL_PERIOD_AMT))) + _
                          val(UnFormat_Number(txtPeriodAmt.Text))
   End Select
   
   If Not AccValidate_Number_FromTo(CStr(totalPeriodAmt), CStr(totalAmt), lblPeriodAmt.Caption & "รวมทั้งหมด", "ราคารวมของสัญญา") Then
      Call SetFocusControl(txtPeriodAmt)
      GoTo BEFORE_EXIT
   End If
   
   ValidatePay = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidatePay")
   Err.Raise gErrhandler.LastErrNo, "ValidatePay", gErrhandler.LastErrMsg
End Function

Private Function ValidateForm() As Boolean
On Error GoTo ErrHandle
   
   ValidateForm = False
   
   Dim i As Integer
   Dim tabCurr As Integer
   
   If Not AccValidate_Lengh(txtF109.Text, lblF109.Caption, 1, txtF109.maxLength, True, True) Then
      Call SetFocusControl(txtF109)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskStartDate.Text, lblStartDate.Caption, True, True) Then
      Call SetFocusControl(mskStartDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskEndDate.Text, lblEndDate.Caption, True) Then
      Call SetFocusControl(mskEndDate)
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo(mskStartDate.Text, mskEndDate.Text, lblStartDate.Caption, lblEndDate.Caption) Then
      Call SetFocusControl(mskStartDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF109Date.Text, lblF109Date.Caption, True, True) Then
      Call SetFocusControl(mskF109Date)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskF109Date.Text, mskEndDate.Text, lblF109Date.Caption, lblEndDate.Caption, DATECMP_GREATER) Then
      Call SetFocusControl(mskF109Date)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF101.Text, lblF101.Caption, 1, txtF101.maxLength, True, True) Then
      Call SetFocusControl(txtF101)
      GoTo BEFORE_EXIT
   End If
   
   If f109_data.GET_F101_ID = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblF101.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtF101)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskF109Date.Text, txtF101Date.Text, lblF109Date.Caption, "วันที่อ้างอิง พ.1-01", DATECMP_LESSER) Then
      Call SetFocusControl(mskF109Date)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSupplierCode.Text, lblSupplierName.Caption, 1, txtSupplierCode.maxLength, True, True) Then
      Call SetFocusControl(txtSupplierCode)
      GoTo BEFORE_EXIT
   End If
   
   If f109_data.GET_SUPPLIER_ID = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblSupplierName.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtSupplierCode)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskFinConDate.Text, lblFinConDate.Caption) Then
      Call SetFocusControl(mskFinConDate)
      GoTo BEFORE_EXIT
   End If
   
   tabCurr = MENU_FORM.TAB_ORDER
   
   For i = 1 To mCArrayOrder.ItemCount
      If gCurrAppPartType = gAppType.App_Part_Type_E Then
            If mCArrayOrder.data(i, GRID_DATA_E.COL_EQ_MAKE_CODE) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqMake.Caption & "แถวที่ " & i) _
                                 , vbExclamation _
                                 , MSG_TITLE_EXCLAMATION)
               If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_ORDER)
               End If
               grdOrder.row = i
               Call SetUI(GRD_ORDER)
               Call SetFocusControl(txtEqMakeCode)
               GoTo BEFORE_EXIT
            End If
            
            If mCArrayOrder.data(i, GRID_DATA_E.COL_EQ_MAKE_CODE) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqModel.Caption & "แถวที่ " & i) _
                                 , vbExclamation _
                                 , MSG_TITLE_EXCLAMATION)
               If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_ORDER)
               End If
               grdOrder.row = i
               Call SetUI(GRD_ORDER)
               Call SetFocusControl(txtEqModelCode)
               GoTo BEFORE_EXIT
            End If
      End If
      
      If mCArrayOrder.data(i, GRID_DATA.COL_PRICE) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblPrice.Caption & " แถวที่ " & i) _
                           , vbExclamation _
                           , MSG_TITLE_EXCLAMATION)
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_ORDER)
         End If
         grdOrder.row = i
         Call SetUI(GRD_ORDER)
         Call SetFocusControl(txtPrice)
         GoTo BEFORE_EXIT
      End If
   Next
   
   tabCurr = MENU_FORM.TAB_RESERVE
   
   If Not AccValidate_BudgetYear(txtExpBudgetYear.Text, lblExpBudgetYear.Caption, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_RESERVE)
      End If
      Call SetFocusControl(txtExpBudgetYear)
      GoTo BEFORE_EXIT
   End If
   
'   If Not AccValidate_Lengh(txtHighwayNo.Text, lblHighwayNo.Caption, 1, txtHighwayNo.maxLength, True, True) Then
'      If Not tabMenu.Selected(tabCurr) Then
'         Call SetFrameSelect(TAB_RESERVE)
'      End If
'      Call SetFocusControl(txtHighwayNo)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not AccValidate_Date(mskAppMoneyDate.Text, lblAppMoneyDate.Caption) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_RESERVE)
      End If
      Call SetFocusControl(mskAppMoneyDate)
      GoTo BEFORE_EXIT
   End If
   
   If mskAppMoneyDate.Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskAppMoneyDate.Text, mskF109Date.Text, lblAppMoneyDate.Caption, "วันที่ทำสัญญา", DATECMP_LESSER) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(mskAppMoneyDate)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date(mskAllocateDocDate.Text, lblAllocateDocDate.Caption) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_RESERVE)
      End If
      Call SetFocusControl(mskAllocateDocDate)
      GoTo BEFORE_EXIT
   End If
   
   If mskAllocateDocDate.Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskAllocateDocDate.Text, mskF109Date.Text, lblAllocateDocDate.Caption, "วันที่ทำสัญญา", DATECMP_LESSER) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(mskAllocateDocDate)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If CBool(chkCompoundFlag.value) Then
      If Not AccValidate_Lengh(txtCompoundYearFr.Text, lblCompoundYearFr.Caption, 1, txtCompoundYearFr.maxLength, True, True) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(txtCompoundYearFr)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Lengh(txtCompoundYearTo.Text, lblCompoundYearTo.Caption, 1, txtCompoundYearTo.maxLength, True, True) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(txtCompoundYearTo)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Number_FromTo(txtCompoundYearFr.Text, txtCompoundYearTo.Text, lblCompoundYearFr.Caption, lblCompoundYearTo.Caption) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(txtCompoundYearFr)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Lengh(txtApprCompoundNo.Text, lblApprCompoundNo.Caption, 1, txtApprCompoundNo.maxLength, True, True) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(txtApprCompoundNo)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date(mskApprCompoundDate.Text, lblApprCompoundDate.Caption, True) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(mskApprCompoundDate)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskApprCompoundDate.Text, mskF109Date.Text, lblApprCompoundDate.Caption, "วันที่ทำสัญญา", DATECMP_LESSER) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(mskApprCompoundDate)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Number(txtApprCompoundAmt.Text, lblApprCompoundAmt.Caption, True, True) Then
         If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_RESERVE)
         End If
         Call SetFocusControl(txtApprCompoundAmt)
         GoTo BEFORE_EXIT
      End If
   End If
   
   tabCurr = MENU_FORM.TAB_BAIL
   
   If Not AccValidate_Number(txtBailPercent.Text, lblBailPercent.Caption, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
            Call SetFrameSelect(TAB_BAIL)
         End If
      Call SetFocusControl(txtBailPercent)
      GoTo BEFORE_EXIT
   End If
   
   Select Case f109_data.GET_BAIL_TYPE
      Case gF109Bail.Cash
         If Not AccValidate_Lengh(txtCashDesc.Text, optBailTypeC.Caption, 1, txtCashDesc.maxLength, True, True) Then
            If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_BAIL)
               End If
            Call SetFocusControl(txtCashDesc)
            GoTo BEFORE_EXIT
         End If
         
      Case gF109Bail.Cheque
         If Not AccValidate_Lengh(cboBankName.Text, optBailTypeT.Caption, 1, 100, True, True) Then
            If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_BAIL)
               End If
            Call SetFocusControl(cboBankName)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtChequeNo.Text, lblChequeNo.Caption, 1, txtChequeNo.maxLength, True, True) Then
            If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_BAIL)
               End If
            Call SetFocusControl(txtChequeNo)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskChequeDate.Text, lblChequeDate.Caption, True) Then
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_BAIL)
            End If
            Call SetFocusControl(mskChequeDate)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskChequeDate.Text, txtF101Date.Text, lblChequeDate.Caption, "วันที่อ้างอิง พ.1-01", DATECMP_LESSER) Then
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_BAIL)
            End If
            Call SetFocusControl(mskChequeDate)
            GoTo BEFORE_EXIT
         End If
         
      Case gF109Bail.Book
         If Not AccValidate_Lengh(cboBailBankName.Text, optBailTypeB.Caption, 1, 100, True, True) Then
            If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_BAIL)
               End If
            Call SetFocusControl(cboBailBankName)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtBailBbBranch.Text, lblBailBbBranch.Caption, 1, txtBailBbBranch.maxLength, True, True) Then
            If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_BAIL)
               End If
            Call SetFocusControl(txtBailBbBranch)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtBailBbName.Text, lblBailBbName.Caption, 1, txtBailBbName.maxLength, True, True) Then
            If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_BAIL)
               End If
            Call SetFocusControl(txtBailBbName)
            GoTo BEFORE_EXIT
         End If
         
         If mskBailBbNo.Text = gConstAccount Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblBailBbNo.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_BAIL)
            End If
            Call SetFocusControl(mskBailBbNo)
            GoTo BEFORE_EXIT
         End If
         
         If Len(Unformat_BookBankNo(mskBailBbNo.Text)) <> 10 Then
            Call MsgBox(GetMsg(Invalid_Data, lblBailBbNo.Caption, " [ต้องเท่ากับ 10 ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION)
            If Not tabMenu.Selected(tabCurr) Then
                  Call SetFrameSelect(TAB_BAIL)
               End If
            Call SetFocusControl(mskBailBbNo)
            GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Date(mskBailBbDate.Text, lblBailBbDate.Caption, True) Then
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_BAIL)
            End If
            Call SetFocusControl(mskBailBbDate)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskBailBbDate.Text, txtF101Date.Text, lblBailBbDate.Caption, "วันที่อ้างอิง พ.1-01", DATECMP_LESSER) Then
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_BAIL)
            End If
            Call SetFocusControl(mskBailBbDate)
            GoTo BEFORE_EXIT
         End If
         
      Case gF109Bail.Other
         If Not AccValidate_Lengh(txtBailOtherDesc.Text, optBailTypeO.Caption, 1, txtBailOtherDesc.maxLength, True, True) Then
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_BAIL)
            End If
            Call SetFocusControl(txtBailOtherDesc)
            GoTo BEFORE_EXIT
         End If
   End Select
   
   tabCurr = MENU_FORM.TAB_PAY
   
   Select Case f109_data.GET_PAY_TYPE
      Case gF109Pay.Full
         Select Case f109_data.GET_CASH_TYPE
            Case gF109Cash.Advance
               If Not AccValidate_Number(txtAdvancePercent.Text, optPayTypeA.Caption, True, True) Then
                  If Not tabMenu.Selected(tabCurr) Then
                     Call SetFrameSelect(TAB_PAY)
                  End If
                  Call SetFocusControl(txtAdvancePercent)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_Number(txtAdvancePeriod.Text, lblAdvancePeriod.Caption, True, True) Then
                  If Not tabMenu.Selected(tabCurr) Then
                     Call SetFrameSelect(TAB_PAY)
                  End If
                  Call SetFocusControl(txtAdvancePeriod)
                  GoTo BEFORE_EXIT
               End If
   
            Case gF109Cash.Transfer
               If Not AccValidate_Lengh(cboCashBankName.Text, optPayTypeT.Caption, 1, 100, True, True) Then
                  If Not tabMenu.Selected(tabCurr) Then
                     Call SetFrameSelect(TAB_PAY)
                  End If
                  Call SetFocusControl(cboCashBankName)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_Lengh(txtBranchName.Text, lblBranchName.Caption, 1, txtBranchName.maxLength, True, True) Then
                  If Not tabMenu.Selected(tabCurr) Then
                     Call SetFrameSelect(TAB_PAY)
                  End If
                  Call SetFocusControl(txtBranchName)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_Lengh(txtCashBbName.Text, lblCashBbName.Caption, 1, txtCashBbName.maxLength, True, True) Then
                  If Not tabMenu.Selected(tabCurr) Then
                     Call SetFrameSelect(TAB_PAY)
                  End If
                  Call SetFocusControl(txtCashBbName)
                  GoTo BEFORE_EXIT
               End If

               If mskCashBbNo.Text = gConstAccount Then
                  Call GetResMsg(0, GetMsg(Missing_Data, lblCashBbNo.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  If Not tabMenu.Selected(tabCurr) Then
                     Call SetFrameSelect(TAB_PAY)
                  End If
                  Call SetFocusControl(mskCashBbNo)
                  GoTo BEFORE_EXIT
               End If
               
               If Len(Unformat_BookBankNo(mskCashBbNo.Text)) <> 10 Then
                  Call MsgBox(GetMsg(Invalid_Data, lblCashBbNo.Caption, " [ต้องเท่ากับ 10 ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION)
                  If Not tabMenu.Selected(tabCurr) Then
                        Call SetFrameSelect(TAB_BAIL)
                     End If
                  Call SetFocusControl(mskCashBbNo)
                  GoTo BEFORE_EXIT
               End If
               
            Case gF109Cash.Other
               If Not AccValidate_Lengh(txtOtherDesc.Text, optPayTypeO.Caption, 1, txtOtherDesc.maxLength, True, True) Then
                  If Not tabMenu.Selected(tabCurr) Then
                     Call SetFrameSelect(TAB_PAY)
                  End If
                  Call SetFocusControl(txtOtherDesc)
                  GoTo BEFORE_EXIT
               End If
         End Select
      
      Case gF109Pay.Period
'         If Not AccValidate_Number(txtInsurPercent.Text, lblInsurPercent.Caption, True, True) Then
'            If Not tabMenu.Selected(tabCurr) Then
'                  Call SetFrameSelect(TAB_PAY)
'               End If
'            Call SetFocusControl(txtInsurPercent)
'            GoTo BEFORE_EXIT
'         End If
         
         If mCArrayPay.ItemCount = 0 Then
            Call MsgBox("กรุณากรอกข้อมูล" & fraPayPeriod.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_PAY)
            End If
            Call SetFocusControl(cmdAddDtl)
            GoTo BEFORE_EXIT
         End If
         
         Dim totalAmt As Double
         Dim totalAmtPay As Double
         
         For i = 1 To mCArrayPay.ItemCount
            totalAmtPay = totalAmtPay + val(UnFormat_Number(mCArrayPay.data(i, GRID_DATA_PAY.COL_PERIOD_AMT)))
         Next
           
         totalAmt = val(UnFormat_Number(txtTotalAmt.Text))
         
         If f109_data.GET_VAT_TYPE = gVatType.ExcVat Then
            totalAmt = totalAmt + val(UnFormat_Number(txtTotalVatAmt.Text))
         End If
         
         If Not CompareDouble(totalAmt, totalAmtPay) Then
            Call MsgBox("รวม" & lblPeriodAmt.Caption & "ทั้งหมด ของ" & _
                         fraPayPeriod.Caption & " มีค่าไม่เท่ากับ ราคารวมทั้งสิ้นของสัญญา กรุณากรอกข้อมูลใหม่", _
                         vbExclamation, MSG_TITLE_EXCLAMATION)
            If Not tabMenu.Selected(tabCurr) Then
               Call SetFrameSelect(TAB_PAY)
            End If
            Call SetFocusControl(grdPay)
            GoTo BEFORE_EXIT
         End If
   End Select
   
   tabCurr = MENU_FORM.TAB_NAME
   
   Dim clsValidate As clsValidateCboOfficer
   Set clsValidate = New clsValidateCboOfficer
   
   clsValidate.GroupName = tabMenu.MenuName(MENU_FORM.TAB_NAME)
   If Not clsValidate.AddCombo(cboApproveName, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboApproveName)
      GoTo BEFORE_EXIT
   End If
   
   If Not clsValidate.AddCombo(cboCreateName, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboCreateName)
      GoTo BEFORE_EXIT
   End If
   
   If Not clsValidate.AddCombo(cboBuyerName, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboBuyerName)
      GoTo BEFORE_EXIT
   End If
   
   If Not clsValidate.AddCombo(cboVenderName, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboVenderName)
      GoTo BEFORE_EXIT
   End If
   
   If Not clsValidate.AddCombo(cboAttestorBuyerName, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboAttestorBuyerName)
      GoTo BEFORE_EXIT
   End If
   
   If Not clsValidate.AddCombo(cboAttVenderName, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboAttVenderName)
      GoTo BEFORE_EXIT
   End If
   
   If cboApproveName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblApproveName.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboApproveName)
      GoTo BEFORE_EXIT
   End If
   
   If cboCreateName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblCreateName.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboCreateName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtApprovePos.Text, lblApprovePos.Caption & lblApproveName.Caption, 1, txtApprovePos.maxLength, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(txtApprovePos)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtCreatePos.Text, lblCreatePos.Caption & lblCreateName.Caption, 1, txtCreatePos.maxLength, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(txtCreatePos)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskApproveDate.Text, lblApproveDate.Caption, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(mskApproveDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskApproveDate.Text, mskF109Date.Text, lblApproveDate.Caption, lblF109Date.Caption, DATECMP_LESSER) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(mskApproveDate)
      GoTo BEFORE_EXIT
   End If
   
   If cboBuyerName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblBuyerName.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboBuyerName)
      GoTo BEFORE_EXIT
   End If
   
   If cboVenderName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblVenderName.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboVenderName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBuyerPos.Text, lblBuyerPos.Caption & lblBuyerName.Caption, 1, txtBuyerPos.maxLength, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(txtBuyerPos)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtVenderPos.Text, lblVenderPos.Caption & lblVenderName.Caption, 1, txtVenderPos.maxLength, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(txtVenderPos)
      GoTo BEFORE_EXIT
   End If
   
   If cboAttestorBuyerName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblAttestorBuyerName.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboAttestorBuyerName)
      GoTo BEFORE_EXIT
   End If
   
   If cboAttVenderName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblAttVenderName.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(cboAttVenderName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtAttestorBuyerPos.Text, lblAttestorBuyerPos.Caption & lblAttestorBuyerName.Caption, 1, txtAttestorBuyerPos.maxLength, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(txtAttestorBuyerPos)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtAttVenderPos.Text, lblAttVenderPos.Caption & lblAttVenderName.Caption, 1, txtAttVenderPos.maxLength, True, True) Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      Call SetFocusControl(txtAttVenderPos)
      GoTo BEFORE_EXIT
   End If
   
   If Not clsValidate.Validate Then
      If Not tabMenu.Selected(tabCurr) Then
         Call SetFrameSelect(TAB_NAME)
      End If
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   ValidateForm = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateForm")
   Err.Raise gErrhandler.LastErrNo, "ValidateForm", gErrhandler.LastErrMsg
End Function

Private Sub grdOrder_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdOrder.row = 0 Or mCArrayOrder.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call SetUI(GRD_ORDER)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdOrder_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdPay_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdPay.row = 0 Or mCArrayPay.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call SetUI(GRD_PAY)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdPay_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optBailTypeB_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetOptionBail
   Call AfterClickOptBail(optBailTypeB.name)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optBailTypeB_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optBailTypeC_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetOptionBail
   Call AfterClickOptBail(optBailTypeC.name)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optBailTypeC_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optBailTypeT_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetOptionBail
   Call AfterClickOptBail(optBailTypeT.name)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optBailTypeT_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optBailTypeO_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetOptionBail
   Call AfterClickOptBail(optBailTypeO.name)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optBailTypeO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPayTypeFull_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   f109_data.SET_PAY_TYPE = gF109Pay.Full
   f109_data.SET_CASH_TYPE = gF109Cash.Advance
   Call ClearUI(PAY_PERD)
   Call SetUI(PAY_FULL)
   Call SetOptionPay
   Call SetOptionPayFull
   Call CalculateAdvanceAmt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPayTypeFull_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPayTypePeriod_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   f109_data.SET_PAY_TYPE = gF109Pay.Period
   Call ClearUI(PAY_FULL)
   Call SetOptionPay
   Call CalculateInsurAmt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPayTypePeriod_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPayTypeA_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call AfterClickOptPay(optPayTypeA.name)
   Call SetOptionPayFull
   Call CalculateAdvanceAmt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPayTypeA_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPayTypeT_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call AfterClickOptPay(optPayTypeT.name)
   Call SetOptionPayFull
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPayTypeT_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPayTypeO_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call AfterClickOptPay(optPayTypeO.name)
   Call SetOptionPayFull
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPayTypeO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApproveName_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtApprovePos.Text = cboApproveName.Text2
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboApproveName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtApprovePos.Text = ""
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboAttestorBuyerName_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtAttestorBuyerPos.Text = cboAttestorBuyerName.Text2
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboAttestorBuyerName_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboAttestorBuyerName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtAttestorBuyerPos.Text = ""
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboAttestorBuyerName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboAttVenderName_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtAttVenderPos.Text = cboAttVenderName.Text2
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboAttVenderName_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboAttVenderName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtAttVenderPos.Text = ""
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboAttVenderName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboBuyerName_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtBuyerPos.Text = cboBuyerName.Text2
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboBuyerName_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboBuyerName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtBuyerPos.Text = ""
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboBuyerName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboCreateName_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtCreatePos.Text = cboCreateName.Text2
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboCreateName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtCreatePos.Text = ""
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboVenderName_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtVenderPos.Text = cboVenderName.Text2
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboVenderName_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboVenderName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If
    
    txtVenderPos.Text = ""
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboVenderName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub chkCompoundFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetChkCompound
   
   If chkCompoundFlag.value Then GoTo BEFORE_EXIT
   
   Call ClearUI(COMPOUND)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCompoundFlag_Click")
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
   
   Call ClearUI
   
   f109_data.SET_BAIL_TYPE = gF109Bail.Cash
   f109_data.SET_CASH_TYPE = gF109Cash.Advance
   Call SetUI(BAIL)
   Call SetUI(PAY_FULL)
   
   FormMode = Add
   Call SetFormMode(FormMode)
   Call SetFrameSelect(TAB_ORDER)
   
   Call SetFocusControl(txtF109)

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

Private Sub cmdAddDtl_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearUI(GRD_PAY)
   txtPeriodNo.Text = Format_Number(mCArrayPay.ItemCount + 1, 0)
   
   PayMode = Add
   Call SetPayMode(PayMode)
   
   Call SetFocusControl(txtPeriodAmt)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDtl_Click")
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
   
   Call ClearUI
   
   If FormMode <> edit Then
      FormMode = initial
      Call SetFormMode(FormMode)
      Call SetFrameSelect(TAB_ORDER)
      Call SetFocusControl(txtF109)
      GoTo BEFORE_EXIT
   End If
   
   f109_data.SET_F109_NO = last_f109_no
   If Not GetF109 Then GoTo BEFORE_EXIT
   Call SetUI
   FormMode = Ready
   Call SetFormMode(FormMode)
   Call SetFrameSelect(TAB_ORDER)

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

Private Sub cmdCancelDtl_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   PayMode = IIf(mCArrayPay.ItemCount > 0, Ready, initial)
   Call SetPayMode(PayMode)
   Call SetUI(GRD_PAY)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDtl_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirmDtl_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidatePay Then GoTo BEFORE_EXIT
   
   Call ModifyGridPay
   
   Call ClearUI(GRD_PAY)
   txtPeriodNo.Text = Format_Number(mCArrayPay.ItemCount + 1, 0)
   Call SetFocusControl(txtPeriodAmt)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirmDtl_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteF109 Then GoTo BEFORE_EXIT
   Call ClearUI
   
   f109_data.SET_BAIL_TYPE = gF109Bail.Cash
   f109_data.SET_CASH_TYPE = gF109Cash.Advance
   Call SetUI(BAIL)
   Call SetUI(PAY_FULL)
   
   FormMode = initial
   Call SetFormMode(FormMode)
   Call SetFrameSelect(TAB_ORDER)
   
   Call SetFocusControl(txtF109)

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

Private Sub cmdDeleteDtl_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim rowSelect As Integer
   rowSelect = grdPay.row

   If rowSelect = 0 And mCArrayPay.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call mCArrayPay.Remove(grdPay.row)
   Call RearrangePayPeriodNo
   
   grdPay.row = IIf(rowSelect > mCArrayPay.ItemCount, mCArrayPay.ItemCount, rowSelect)
   
   PayMode = IIf(mCArrayPay.ItemCount > 0, Ready, initial)
   Call SetPayMode(PayMode)
   Call SetUI(GRD_PAY)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDtl_Click")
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

   FormMode = edit
   Call SetFormMode(FormMode)
   
   PayMode = Ready
   Call SetPayMode(PayMode)
   
   Call SetSupplierByF101
   Call SetFocusControl(txtF109)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetailE_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF109_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LstF109 Then GoTo BEFORE_EXIT
   If Not GetF109 Then GoTo BEFORE_EXIT
   Call SetUI(ALL)
   FormMode = Ready
   Call SetFormMode(FormMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF109_Click")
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
   
   If Not LstF109 Then GoTo BEFORE_EXIT
   If Not GetF109 Then GoTo BEFORE_EXIT
   Call SetUI(ALL)
   FormMode = Ready
   Call SetFormMode(FormMode)
   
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateOrder Then GoTo BEFORE_EXIT
   
   Call ModifyGridOrder
   Call CalculateVat
   Call SetUI(TOTAL_AMOUNT)
   
   Call CalculateAdvanceAmt
   Call CalculateBailAmt
   Call CalculateInsurAmt
   Call CalculatePeriodInsurAmt
   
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

Private Sub cmdAllocateDocDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskAllocateDocDate)
   Call SetHighLightMaskEdBox(mskAllocateDocDate)
   Call SetFocusControl(mskAllocateDocDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAllocateDocDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAppMoneyDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskAppMoneyDate)
   Call SetHighLightMaskEdBox(mskAppMoneyDate)
   Call SetFocusControl(mskAppMoneyDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAppMoneyDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprCompoundDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskApprCompoundDate)
   Call SetHighLightMaskEdBox(mskApprCompoundDate)
   Call SetFocusControl(mskApprCompoundDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprCompoundDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApproveDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskApproveDate)
   Call SetHighLightMaskEdBox(mskApproveDate)
   Call SetFocusControl(mskApproveDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApproveDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBailBbDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskBailBbDate)
   Call SetHighLightMaskEdBox(mskBailBbDate)
   Call SetFocusControl(mskBailBbDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBailBbDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChequeDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskChequeDate)
   Call SetHighLightMaskEdBox(mskChequeDate)
   Call SetFocusControl(mskChequeDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChequeDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDtl_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidatePay Then GoTo BEFORE_EXIT

   Call ModifyGridPay

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDtl_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEndDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskEndDate)
   Call SetHighLightMaskEdBox(mskEndDate)
   Call SetFocusControl(mskEndDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEndDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF109Date_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskF109Date)
   Call SetHighLightMaskEdBox(mskF109Date)
   Call SetFocusControl(mskF109Date)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF109Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFinConDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskFinConDate)
   Call SetHighLightMaskEdBox(mskFinConDate)
   Call SetFocusControl(mskFinConDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFinConDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB05
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB05

   Call Load(frmPrev)
   
   clsRpt.SET_VSP = frmPrev.mSVSP
   clsRpt.SET_F109_ID = f109_data.GET_F109_ID
   
   If Not clsRpt.Preview Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Call GetUI
   
   If Not SaveF109 Then GoTo BEFORE_EXIT
   If Not GetF109() Then GoTo BEFORE_EXIT
   Call SetUI(F109_NO_TXT)
   FormMode = Ready
   Call SetFormMode(FormMode)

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

Private Sub cmdStartDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskStartDate)
   Call SetHighLightMaskEdBox(mskStartDate)
   Call SetFocusControl(mskStartDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdStartDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqMakeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstEqMake Then GoTo BEFORE_EXIT
   Call ClearUI(EQUIP_MODEL)
   Call SetUI(EQUIP_MAKE)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqMakeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqModelCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, False) Then
      Call SetFocusControl(txtEqMakeCode)
      GoTo BEFORE_EXIT
   End If
   
   If f109_data.GET_EQ_MAKE_NAME = "" Then
      If Not GetEqMake(txtEqMakeCode.Text) Then GoTo BEFORE_EXIT
      Call SetUI(EQUIP_MAKE_NO_TXT)
   End If
   
   If Not LstEqModel Then GoTo BEFORE_EXIT
   Call SetUI(EQUIP_MODEL)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqModelCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF101_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LstF101 Then GoTo BEFORE_EXIT
   If Not GetRefF101() Then GoTo BEFORE_EXIT
   Call SetUI(F101)
   Call SetFormMode(FormMode)
   Call SetSupplierByF101
   
   PayMode = initial
   Call SetPayMode(initial)
   
   Call CalculateAdvanceAmt
   Call CalculateBailAmt
   Call CalculateInsurAmt
   
   If f109_data.GET_PAY_TYPE = gF109Pay.Period Then
      Call ClearUI(PAY_PERD)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF101_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstSupplier Then GoTo BEFORE_EXIT
   If Not GetSupplier() Then GoTo BEFORE_EXIT
   Call SetUI(SUPPLIER)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tabMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetFrameSelect(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAdvanceAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call CalculateAdvanceAmt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAdvanceAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAdvancePercent_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call CalculateAdvanceAmt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAdvancePercent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBailPercent_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call CalculateBailAmt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBailPercent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtChequeNo.Text = IIf(val(txtChequeNo.Text) > 0, txtChequeNo.Text, "")
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqMakeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f109_data.GET_EQ_MAKE_NAME = "" Then GoTo BEFORE_EXIT
   f109_data.SET_EQ_MAKE_CODE = ""
   Call ClearUI(EQUIP_MAKE_NO_TXT)
   Call ClearUI(EQUIP_MODEL)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, False) Then
      Call SetFocusControl(txtEqMakeCode)
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqMake(txtEqMakeCode.Text) Then GoTo BEFORE_EXIT
   Call SetUI(EQUIP_MAKE_NO_TXT)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqModelCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f109_data.GET_EQ_MODEL_NAME = "" Then GoTo BEFORE_EXIT
   f109_data.SET_EQ_MODEL_CODE = ""
   Call ClearUI(EQUIP_MODEL_NO_TXT)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqModelCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, False) Then
      Call SetFocusControl(txtEqMakeCode)
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqMake(txtEqMakeCode.Text) Then GoTo BEFORE_EXIT
   Call SetUI(EQUIP_MAKE_NO_TXT)
   
   If Not AccValidate_Lengh(txtEqModelCode.Text, lblEqModel.Caption, 1, txtEqModelCode.maxLength, True, False) Then
      Call SetFocusControl(txtEqModelCode)
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqModel(txtEqMakeCode.Text, txtEqModelCode.Text) Then GoTo BEFORE_EXIT
   Call SetUI(EQUIP_MODEL_NO_TXT)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f109_data.GET_F101_ID = "" Then GoTo BEFORE_EXIT
   
   Call ClearUI(F101_NO_TXT)
   Call SetFormMode(FormMode)
   
   PayMode = initial
   Call SetPayMode(initial)
   
   Call CalculateAdvanceAmt
   Call CalculateBailAmt
   Call CalculateInsurAmt
   
   If f109_data.GET_PAY_TYPE = gF109Pay.Period Then
      Call ClearUI(PAY_PERD)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtF101.Text, "อ้างอิง พ.1-01", 1, txtF101.maxLength, True, False) Then
      Call SetFocusControl(txtF101)
      GoTo BEFORE_EXIT
   End If
   
   f109_data.SET_F101_NO = txtF101.Text
   If Not GetRefF101 Then GoTo BEFORE_EXIT
   Call SetUI(F101_NO_TXT)
   Call SetFormMode(FormMode)
   Call SetSupplierByF101
   
   PayMode = initial
   Call SetPayMode(initial)
   
   Call CalculateAdvanceAmt
   Call CalculateBailAmt
   Call CalculateInsurAmt
   
   If f109_data.GET_PAY_TYPE = gF109Pay.Period Then
      Call ClearUI(PAY_PERD)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF109_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   If f109_data.GET_F109_ID = "" Then GoTo BEFORE_EXIT
   
   Call ClearUI(F109_NO_TXT)
   FormMode = initial
   Call SetFormMode(FormMode)
   Call SetFrameSelect(TAB_ORDER)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF109_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      Call SetFocusControl(txtF109)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF109.Text, lblF109.Caption, 1, txtF109.maxLength, True, False) Then
      Call SetFocusControl(txtF109)
      GoTo BEFORE_EXIT
   End If
   
   f109_data.SET_F109_NO = txtF109.Text
   If Not GetF109 Then GoTo BEFORE_EXIT
   
   Call SetUI(F109_NO_TXT)
   FormMode = Ready
   Call SetFormMode(FormMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInsurPercent_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call CalculateInsurAmt
   Call CalculatePeriodInsurAmt
   
   If mCArrayPay.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call CalculateGridInsurAmt
   
   If PayMode <> Add Then
      Call SetUI(GRD_PAY)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtInsurPercent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPeriodAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call CalculatePeriodInsurAmt

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPeriodAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtTotalPrice.Text = Format_Number(val(UnFormat_Number(txtPrice.Text)) * _
                                      val(UnFormat_Number(txtQuantity.Text)), , , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f109_data.GET_SUPPLIER_ID = "" Then GoTo BEFORE_EXIT
   
   f109_data.SET_SUPPLIER_ID = ""
   Call ClearUI(SUPPLIER_NO_TXT)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtSupplierCode.Text, lblSupplierName.Caption, 1, txtSupplierCode.maxLength, True, False) Then
      Call SetFocusControl(txtSupplierCode)
      GoTo BEFORE_EXIT
   End If
   
   f109_data.SET_SUPPLIER_CODE = txtSupplierCode.Text
   If Not GetSupplier() Then GoTo BEFORE_EXIT
   Call SetUI(SUPPLIER_NO_TXT)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Call Unload(Me)
End Sub
