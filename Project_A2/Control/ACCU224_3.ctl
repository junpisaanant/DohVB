VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.UserControl ACCU224_3 
   BackStyle       =   0  'Transparent
   ClientHeight    =   8235
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13710
   LockControls    =   -1  'True
   ScaleHeight     =   8235
   ScaleWidth      =   13710
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   4515
      Index           =   4
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.Frame fraFatType 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3500
         Index           =   0
         Left            =   150
         TabIndex        =   19
         Top             =   1800
         Width           =   7575
         Begin VB.CommandButton cmdDebtorName 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   4860
            TabIndex        =   22
            Top             =   270
            Width           =   375
         End
         Begin EMS.SmartTextBox txtInstalmentDocNo 
            Height          =   315
            Left            =   5460
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   630
            Width           =   1905
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtOweDocNO 
            Height          =   315
            Index           =   0
            Left            =   1845
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   630
            Width           =   1980
            _ExtentX        =   3493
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
         Begin EMS.SmartTextBox txtMaxPaySeq 
            Height          =   315
            Left            =   4275
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   1350
            Width           =   705
            _ExtentX        =   1244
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
         Begin EMS.SmartTextBox txtPeriodQty 
            Height          =   315
            Left            =   4275
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   990
            Width           =   705
            _ExtentX        =   1244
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
         Begin EMS.SmartTextBox txtTotalPayAmt 
            Height          =   315
            Index           =   0
            Left            =   4950
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   3060
            Width           =   2010
            _ExtentX        =   3545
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtPayMonthAmt 
            Height          =   315
            Left            =   5910
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   990
            Width           =   1440
            _ExtentX        =   2540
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1230
            Left            =   195
            TabIndex        =   27
            Top             =   1770
            Width           =   7155
            _ExtentX        =   12621
            _ExtentY        =   2170
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            TabKeyBehavior  =   1
            ColumnAutoResize=   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            SelectionStyle  =   1
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ItemCount       =   1
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "ACCU224_3.ctx":0000
            FormatStyle(2)  =   "ACCU224_3.ctx":015C
            FormatStyle(3)  =   "ACCU224_3.ctx":020C
            FormatStyle(4)  =   "ACCU224_3.ctx":02C0
            FormatStyle(5)  =   "ACCU224_3.ctx":0398
            FormatStyle(6)  =   "ACCU224_3.ctx":0450
            FormatStyle(7)  =   "ACCU224_3.ctx":0530
            ImageCount      =   0
            PrinterProperties=   "ACCU224_3.ctx":0550
         End
         Begin EMS.SmartTextBox txtDebtorName 
            Height          =   315
            Index           =   0
            Left            =   1845
            TabIndex        =   28
            Top             =   270
            Width           =   2955
            _ExtentX        =   5212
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
         Begin EMS.SmartTextBox txtOweAmt 
            Height          =   315
            Left            =   1845
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   990
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   64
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
         Begin EMS.SmartTextBox txtMaxPayAmt 
            Height          =   315
            Left            =   1830
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1350
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRemainAmt 
            Height          =   315
            Left            =   5910
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   1350
            Width           =   1440
            _ExtentX        =   2540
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtIndeptedDate 
            Height          =   315
            Left            =   6165
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   270
            Width           =   1200
            _ExtentX        =   2117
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตั้งหนี้"
            Height          =   195
            Left            =   5355
            TabIndex        =   67
            Top             =   270
            Width           =   720
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   22
            Left            =   7005
            TabIndex        =   42
            Top             =   3120
            Width           =   285
         End
         Begin VB.Label lblTotal_Frame4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมทั้งสิ้น"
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
            Index           =   0
            Left            =   4080
            TabIndex        =   41
            Top             =   3120
            Width           =   780
         End
         Begin VB.Label lblTax_Frame4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชำระ/งวด"
            Height          =   195
            Index           =   0
            Left            =   5145
            TabIndex        =   40
            Top             =   990
            Width           =   690
         End
         Begin VB.Label lblMoney5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชำระแล้ว (งวด)"
            Height          =   195
            Left            =   3165
            TabIndex        =   39
            Top             =   1350
            Width           =   1050
         End
         Begin VB.Label lblMoney4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนงวด"
            Height          =   195
            Left            =   3450
            TabIndex        =   38
            Top             =   990
            Width           =   765
         End
         Begin VB.Label lblMoney3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "คงเหลือ"
            Height          =   195
            Left            =   5295
            TabIndex        =   37
            Top             =   1350
            Width           =   540
         End
         Begin VB.Label ชำระแล้ว 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชำระแล้วเป็นเงิน"
            Height          =   195
            Left            =   555
            TabIndex        =   36
            Top             =   1350
            Width           =   1215
         End
         Begin VB.Label lblMoney1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "วงเงินที่ตั้งหนี้"
            Height          =   195
            Left            =   825
            TabIndex        =   35
            Top             =   990
            Width           =   945
         End
         Begin VB.Label lblDebtorName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อลูกหนี้ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   1140
            TabIndex        =   34
            Top             =   270
            Width           =   660
         End
         Begin VB.Label Label3 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสือรับสภาพหนี้"
            Height          =   225
            Left            =   105
            TabIndex        =   33
            Top             =   630
            Width           =   1665
         End
         Begin VB.Label Label4 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่สัญญาผ่อนชำระ"
            Height          =   195
            Left            =   3945
            TabIndex        =   32
            Top             =   630
            Width           =   1425
         End
      End
      Begin VB.Frame fraFatType 
         BackColor       =   &H00C0C0FF&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3500
         Index           =   1
         Left            =   -600
         TabIndex        =   1
         Top             =   480
         Width           =   8685
         Begin VB.CommandButton cmdDebtorName 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   5925
            TabIndex        =   3
            Top             =   300
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOweDocNO 
            Height          =   315
            Index           =   1
            Left            =   2400
            TabIndex        =   2
            Top             =   1020
            Width           =   3525
            _ExtentX        =   6218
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   2400
            TabIndex        =   4
            Top             =   1380
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtTotalPayAmt 
            Height          =   315
            Index           =   1
            Left            =   2400
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   2100
            Width           =   2055
            _ExtentX        =   3625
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtVatAmt 
            Height          =   315
            Left            =   2400
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2055
            _ExtentX        =   3625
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtDebtorName 
            Height          =   315
            Index           =   1
            Left            =   2400
            TabIndex        =   7
            Top             =   300
            Width           =   3525
            _ExtentX        =   6218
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
         Begin MSMask.MaskEdBox mskCardId 
            Height          =   315
            Left            =   2400
            TabIndex        =   65
            Top             =   660
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   16
            Left            =   4530
            TabIndex        =   16
            Top             =   1740
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   15
            Left            =   4530
            TabIndex        =   15
            Top             =   2100
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   11
            Left            =   4530
            TabIndex        =   14
            Top             =   1380
            Width           =   285
         End
         Begin VB.Label lblDebtorName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   1650
            TabIndex        =   13
            Top             =   300
            Width           =   645
         End
         Begin VB.Label lbl_Payment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   6
            Left            =   1080
            TabIndex        =   12
            Top             =   1380
            Width           =   1215
         End
         Begin VB.Label lblVatDesc 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมภาษีมูลค่าเพิ่ม"
            Height          =   195
            Left            =   315
            TabIndex        =   11
            Top             =   1740
            Width           =   1980
         End
         Begin VB.Label lbl_Total 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมทั้งสิ้น"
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
            Index           =   1
            Left            =   1515
            TabIndex        =   10
            Top             =   2100
            Width           =   780
         End
         Begin VB.Label Label2 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสือรับสภาพหนี้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   615
            TabIndex        =   9
            Top             =   1020
            Width           =   1680
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขประจำตัวประชาชน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   8
            Top             =   660
            Width           =   1560
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชำระด้วย"
         Height          =   3500
         Left            =   7740
         TabIndex        =   46
         Top             =   500
         Width           =   3555
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   990
            Style           =   2  'Dropdown List
            TabIndex        =   55
            Top             =   900
            Width           =   2145
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   90
            TabIndex        =   50
            Top             =   585
            Value           =   -1  'True
            Width           =   825
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   90
            TabIndex        =   49
            Top             =   270
            Width           =   855
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2160
            Style           =   1  'Graphical
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   2430
            Width           =   375
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   990
            Style           =   2  'Dropdown List
            TabIndex        =   47
            Top             =   1290
            Width           =   2460
         End
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   990
            TabIndex        =   51
            Top             =   1650
            Width           =   2430
            _ExtentX        =   4286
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
         Begin EMS.SmartTextBox txtRvChequeNo 
            Height          =   315
            Left            =   990
            TabIndex        =   52
            Top             =   2040
            Width           =   2100
            _ExtentX        =   3704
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
            Left            =   990
            TabIndex        =   53
            Top             =   2430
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
         Begin EMS.SmartTextBox txtTotCheque 
            Height          =   315
            Left            =   990
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   2790
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   12582912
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtTotCash 
            Height          =   315
            Left            =   990
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   270
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   12582912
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   3165
            TabIndex        =   64
            Top             =   270
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   63
            Top             =   1290
            Width           =   825
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   3165
            TabIndex        =   62
            Top             =   2790
            Width           =   285
         End
         Begin VB.Label lblTotalCheque 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Left            =   165
            TabIndex        =   61
            Top             =   2790
            Width           =   765
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   450
            TabIndex        =   60
            Top             =   2430
            Width           =   480
         End
         Begin VB.Label lblRvChequeNo 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   285
            TabIndex        =   59
            Top             =   2040
            Width           =   645
         End
         Begin VB.Label lblRvChequeBrance 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   600
            TabIndex        =   58
            Top             =   1650
            Width           =   330
         End
         Begin VB.Label lblRvChequeType 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   75
            TabIndex        =   57
            Top             =   900
            Width           =   855
         End
      End
      Begin VB.OptionButton optFatType 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ลูกหนี้สัญญาผ่อนชำระ"
         Height          =   255
         Index           =   0
         Left            =   3510
         TabIndex        =   18
         Top             =   200
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.OptionButton optFatType 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ลูกหนี้ชำระครั้งเดียว"
         Height          =   255
         Index           =   1
         Left            =   1395
         TabIndex        =   17
         Top             =   210
         Width           =   1815
      End
      Begin EMS.SmartTextBox txtDispenserName 
         Height          =   315
         Left            =   1320
         TabIndex        =   43
         Top             =   4080
         Width           =   9945
         _ExtentX        =   17542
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
      Begin VB.Label lblUserType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทลูกหนี้"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   180
         TabIndex        =   45
         Top             =   230
         Width           =   975
      End
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   4
         Left            =   225
         TabIndex        =   44
         Top             =   4140
         Width           =   930
      End
   End
End
Attribute VB_Name = "ACCU224_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_3"
Private Const SCREEN_ID = "ACCU224_3"
Private Const TITLE_NAME = "ACCU224_3"
Private Const FAT_TYPE_P As Long = 1 ' p = ลูกหนี้ชำระครั้งเดียว
Private Const FAT_TYPE_I As Long = 0 ' i = ลูกหนี้ผ่อนชำระ

Private Enum COL
   CHK
   PAY_SEQ_NO
   PAY_MONTH_YEAR
   PAY_AMT
   DEB_D_ID
   PAY_MONTH
   PAY_YEAR
   count
End Enum

Private iMode  As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mClsJourna As clsAccJournal
Private mClsRenter As clsRenter

Event InvlidPrecondition(ControlName As String)
Private mArrayBank As CgrdArray
Private mBudgetYear As String
Private mRevenueTypeId As String
Private mRefDocType As String
Private mVatFlag As Boolean
Private mOrgId As String
Private mRCode As String
Private mPayType As String
Private mSendFlag As String
Private mRcpNo As String
Private mRcpDate As String
Private mDocBudgetYear As String
Private mVatPercent As String
Private mFatType As String

Public Property Let VatPercent(val As String)
   mVatPercent = val
End Property

Public Property Get rcpNo() As String
   rcpNo = mRcpNo
End Property
Public Property Let RcpDate(val As String)
   mRcpDate = val
End Property
Public Property Let SendFlag(val As String)
   mSendFlag = val
End Property
Public Property Let rcpNo(val As String)
   mRcpNo = val
End Property

Public Property Set ClsLockUI(val As ClsLockUI)
   Set mLock = val
End Property
Public Property Let VatFlag(val As Boolean)
   mVatFlag = val
End Property

Public Property Let budgetYear(val As String)
   mBudgetYear = val
   mDocBudgetYear = val
End Property

Public Property Let revenueTypeId(val As String)
    mRevenueTypeId = val
End Property
Public Property Get rcode() As Long
   rcode = mRCode
End Property
Public Property Get revenueTypeId() As String
   revenueTypeId = mRevenueTypeId
End Property
Public Property Get fatType() As String
   fatType = mFatType
End Property

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
      
   optFatType(FAT_TYPE_P).Enabled = bVal
   optFatType(FAT_TYPE_I).Enabled = bVal
   txtDebtorName(0).Locked = Not bVal
   txtDebtorName(1).Locked = Not bVal
   cmdDebtorName(0).Enabled = bVal
   cmdDebtorName(1).Enabled = bVal
   mskCardId.Enabled = bVal
   txtOweDocNo(1).Locked = Not bVal
   txtPayAmt.Locked = Not bVal
   
   txtDispenserName.Locked = Not bVal
   optCash.Enabled = bVal
   optCheqe.Enabled = bVal
   grdData.AllowEdit = bVal
   bVal = optCheqe.value And bVal
   
   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   txtRvChequeBrance.Locked = Not bVal
   txtRvChequeNo.Locked = Not bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCOntrol")
   err.Raise gErrhandler.LastErrNo, "EnableCOntrol", gErrhandler.LastErrMsg
End Sub

Public Function SetMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = sMode
   If sMode = Initial Then
      UserControl.Extender.TabStop = False
   Else
      UserControl.Extender.TabStop = True
   End If
   
   Select Case sMode
      Case Initial

         Call EnableControl(False)
      Case Add, edit
         
         Call EnableControl(True)
      Case Ready
         
         Call EnableControl(False)
         
   End Select
   
            
   lblVatDesc.Caption = "รวมภาษีมูลค่าเพิ่ม"
   If val(mVatPercent) > 0 And mVatFlag Then lblVatDesc.Caption = lblVatDesc.Caption & " " & mVatPercent & " %"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Function

Public Function ClearField(Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control
   
   
   For Each ctrl In UserControl.Controls
      If ctrl.name <> txtDebtorName(0).name Then
         Call ClearControlData(ctrl)
      Else
         If bClearHeader Then
            Call ClearControlData(ctrl)
         End If
      End If
   Next ctrl
   
   txtDebtorName(0).tag = ""
   txtDebtorName(1).tag = ""
   optCash.value = True
   mFatType = ""
   If bClearHeader Then SetDefaultControl
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Sub OnCmdDeptornameClick(Index As Integer)
On Error GoTo ErrHandle
   Dim frm224 As frmACCS224_3s
   Dim frm143 As frmEMSS143_2
   Set frm143 = New frmEMSS143_2
   Set frm224 = New frmACCS224_3s
   
   
'Private Const FAT_TYPE_P As Long = 0 ' p = ลูกหนี้ชำระครั้งเดียว0
'Private Const FAT_TYPE_I As Long = 1 ' i = ลูกหนี้ผ่อนชำระ

   If Index = FAT_TYPE_I Then
      frm224.Show vbModal
      If frm224.pCancel Then GoTo BEFORE_EXIT
      txtDebtorName(Index).Text = frm224.pDebtorName
      txtDebtorName(Index).tag = frm224.pDebtorId
      Call A2_GetFatalityDebtorForRcp

   ElseIf Index = FAT_TYPE_P Then
      frm143.P_STATUS = "Y"
      frm143.Show vbModal
      If frm143.firstName = "" Then GoTo BEFORE_EXIT
      txtDebtorName(Index).Text = FormatFullName(frm143.titleName, frm143.firstName, frm143.lastName)
      txtDebtorName(Index).tag = ""
      mskCardId.Text = frm143.cardId
   End If
   
   txtDispenserName.Text = txtDebtorName(Index).Text
   
BEFORE_EXIT:
   Unload frm143
   Unload frm224
   Exit Sub
ErrHandle:
   Unload frm143
   Unload frm224
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdDeptornameClick")
   err.Raise gErrhandler.LastErrNo, "OnCmdDeptornameClick", gErrhandler.LastErrMsg
End Sub
Private Sub cmdDebtorName_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnCmdDeptornameClick(Index)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDebtorName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub OnGridClick()
On Error GoTo ErrHandle
   Dim row As Long
   Dim i As Long
   Dim totalAmt As Double
   row = grdData.row
   
   
   If row < 1 Or mCArray.ItemCount <= 0 Or grdData.COL <> COL.CHK + 1 Then GoTo BEFORE_EXIT
   totalAmt = 0
   mCGridEx.RefreshRowIndex (row)
   For i = 1 To row - 1
      mCArray(i, COL.CHK) = vbChecked
      totalAmt = totalAmt + StrToDbl(mCArray(i, COL.PAY_AMT))
   Next i
   If val(mCArray(row, COL.CHK)) <> 0 Then
      totalAmt = totalAmt + StrToDbl(mCArray(row, COL.PAY_AMT))
   End If
   For i = row + 1 To mCArray.ItemCount
      mCArray(i, COL.CHK) = vbUnchecked
   Next i
   
   mCGridEx.Rebind
   grdData.row = row
   txtTotalPayAmt(FAT_TYPE_I).Text = Format_Money(CStr(totalAmt))
   Call OnOptMoneyTypeChange(iMode = Add)
   
BEFORE_EXIT:
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGridClick")
   err.Raise gErrhandler.LastErrNo, "OnGridClick", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnGridClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardId_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskCardId)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub optCash_Click()
On Error GoTo ErrHandle
   
   Call OnOptMoneyTypeChange(iMode = Add)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCash_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCheqe_Click()
On Error GoTo ErrHandle
   Call OnOptMoneyTypeChange(iMode = Add)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCheqe_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnOptMoneyTypeChange(bVal As Boolean)
On Error GoTo ErrHandle
Dim sColor As String
   If optCash.value Then
      sColor = vbBlack
   ElseIf optCheqe.value Then
      sColor = &HFF0000
   End If
      
   lblRvChequeBrance.ForeColor = sColor
   lblDate.ForeColor = sColor
   lblRvChequeType.ForeColor = sColor
   lblBank.ForeColor = sColor
   lblRvChequeNo.ForeColor = sColor
   lblDate.ForeColor = sColor
   lblTotalCheque.ForeColor = sColor
   
   bVal = optCheqe.value And bVal
   
   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   txtRvChequeBrance.Locked = Not bVal
   txtRvChequeNo.Locked = Not bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   Call CLearCashField
   Call CLearChequeField
   Call OnMoneyChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptMoneyTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnOptMoneyTypeChange", gErrhandler.LastErrMsg
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
      txtTotalPayAmt(FAT_TYPE_I).Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub ClerFatField()
On Error GoTo ErrHandle
   
   If optFatType(FAT_TYPE_I).value Then
      txtDebtorName(FAT_TYPE_P).Text = ""
      mskCardId.Text = ClearMskEd(mskCardId)
      txtOweDocNo(FAT_TYPE_P).Text = ""
      txtPayAmt.Text = ""
      txtVatAmt.Text = ""
      txtTotalPayAmt(FAT_TYPE_P).Text = ""
   ElseIf optFatType(FAT_TYPE_P).value Then
      txtDebtorName(FAT_TYPE_I).Text = ""
      txtDebtorName(FAT_TYPE_I).tag = ""
      txtOweDocNo(FAT_TYPE_I).Text = ""
      cmdDebtorName(FAT_TYPE_I).tag = ""
      txtInstalmentDocNo.Text = ""
      txtOweAmt.Text = ""
      txtPeriodQty.Text = ""
      txtPayMonthamt.Text = ""
      txtMaxPayAmt.Text = ""
      txtMaxPaySeq.Text = ""
      txtRemainAmt.Text = ""
      txtIndeptedDate.Text = ""
      Call ClearGrid
   End If
   
   txtDispenserName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClerFatField")
   err.Raise gErrhandler.LastErrNo, "ClerFatField", gErrhandler.LastErrMsg
End Sub
Private Sub OnOptFatChange()
On Error GoTo ErrHandle
      
   If optFatType(FAT_TYPE_I).value Then
      fraFatType(FAT_TYPE_P).Visible = False
      fraFatType(FAT_TYPE_I).Visible = True
      mFatType = "I"
   ElseIf optFatType(FAT_TYPE_P).value Then
      fraFatType(FAT_TYPE_P).Visible = True
      fraFatType(FAT_TYPE_I).Visible = False
      mFatType = "P"
   End If
   
   Call ClerFatField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptFatChange")
   err.Raise gErrhandler.LastErrNo, "OnOptFatChange", gErrhandler.LastErrMsg
End Sub
Private Sub optFatType_Click(Index As Integer)
On Error GoTo ErrHandle
   Call OnOptFatChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optFatType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OntxtPayAmtChange()
On Error GoTo ErrHandle
   If mVatFlag Then txtVatAmt.Text = Format_Money(CStr(StrToDbl(txtPayAmt.Text) * (mVatPercent / 100)))
   txtTotalPayAmt(FAT_TYPE_P).Text = Format_Money(CStr(StrToDbl(txtPayAmt.Text) + StrToDbl(txtVatAmt.Text)))
   Call OnMoneyChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OntxtPayAmtChange")
   err.Raise gErrhandler.LastErrNo, "OntxtPayAmtChange", gErrhandler.LastErrMsg
End Sub

Private Sub txtDebtorName_Change(Index As Integer)
On Error GoTo ErrHandle

    txtDispenserName.Text = txtDebtorName(Index).Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDebtorName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayAmt_Change()
On Error GoTo ErrHandle
   Call OntxtPayAmtChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtVatAmt_Change()
On Error GoTo ErrHandle

   Call OntxtPayAmtChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVatAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub UserControl_Initialize()
On Error GoTo ErrHandle

   Call SET_UI
   Call Init_Usercontrol_Style
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserControl_Initialize")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub Init_Usercontrol_Style()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In UserControl
      If TypeOf ctrl Is CommandButton Then
            ctrl.MousePointer = 99
            ctrl.MouseIcon = LoadResPicture(102, vbResIcon)
      End If
   Next ctrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Usercontrol_Style")
   err.Raise gErrhandler.LastErrNo, "Init_Usercontrol_Style", gErrhandler.LastErrMsg
End Sub

Public Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   cboBank.listindex = -1
   cboRvChequeType.listindex = -1
   optCash.value = True
   optFatType(FAT_TYPE_P).value = True
   
   Call OnOptMoneyTypeChange(False)
   Call OnOptFatChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

Public Sub InitControl(cbo As ComboBox, mArray As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
   cboBank.Clear
      
   Call CloneCGridArray(mArray, mArrayBank)
   Call CopyCombo(cbo, cboBank)
   
   cboRvChequeType.Clear
   cboRvChequeType.AddItem "เช็คที่สั่งจ่ายคลัง"
   cboRvChequeType.AddItem "เช็คต่างธนาคาร / สาขา"
   lblVatDesc.Caption = "รวมภาษีมูลค่าเพิ่ม"
   If val(mVatPercent) > 0 Then lblVatDesc.Caption = " " & mVatPercent & " %"
      
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitControl")
   err.Raise gErrhandler.LastErrNo, "InitControl", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle
Dim i As Integer
   
   
   Set mArrayBank = New CgrdArray
   
   Call initGrid
   
   fraFatType(FAT_TYPE_I).Top = 500
   fraFatType(FAT_TYPE_I).Left = 90
   fraFatType(FAT_TYPE_I).Width = 7575
   fraFatType(FAT_TYPE_I).Height = 3500
   fraFatType(FAT_TYPE_I).BackColor = COLOR_TAB_PANEL
   
   fraFatType(FAT_TYPE_P).Top = fraFatType(FAT_TYPE_I).Top
   fraFatType(FAT_TYPE_P).Left = fraFatType(FAT_TYPE_I).Left
   fraFatType(FAT_TYPE_P).Width = fraFatType(FAT_TYPE_I).Width
   fraFatType(FAT_TYPE_P).Height = fraFatType(FAT_TYPE_I).Height
   fraFatType(FAT_TYPE_P).BackColor = COLOR_TAB_PANEL
   
   fraFatType(FAT_TYPE_P).Visible = False
   fraFatType(FAT_TYPE_I).Visible = False
   
   i = 0
   
   Call SetCtrlProperty(optFatType(FAT_TYPE_P), i)
   Call SetCtrlProperty(optFatType(FAT_TYPE_I), i)
   Call SetSmartTextBoxProperty(txtDebtorName(0), i, True, , 100)
   Call SetCtrlProperty(cmdDebtorName(0), i)
   Call SetSmartTextBoxProperty(txtIndeptedDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtOweDocNo(0), i, True)
   Call SetSmartTextBoxProperty(txtInstalmentDocNo, i, True)
   Call SetSmartTextBoxProperty(txtOweAmt, i, True)
   Call SetSmartTextBoxProperty(txtPeriodQty, i, True)
   Call SetSmartTextBoxProperty(txtPayMonthamt, i, True)
   Call SetSmartTextBoxProperty(txtMaxPayAmt, i, True)
   Call SetSmartTextBoxProperty(txtMaxPaySeq, i, True)
   Call SetSmartTextBoxProperty(txtRemainAmt, i, True)
   Call SetCtrlProperty(grdData, i)
   Call SetSmartTextBoxProperty(txtTotalPayAmt(0), i, True)
   
   Call SetSmartTextBoxProperty(txtDebtorName(1), i, , , 100)
   Call SetCtrlProperty(cmdDebtorName(1), i)
   Call SetCtrlProperty(mskCardId, i)
   Call SetSmartTextBoxProperty(txtOweDocNo(1), i, , , 40)
   Call SetSmartTextBoxProperty(txtPayAmt, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtVatAmt, i, Not mVatFlag, eCurrency)
   Call SetSmartTextBoxProperty(txtTotalPayAmt(1), i, True)
   
   Call SetCtrlProperty(optCash, i)
   Call SetCtrlProperty(optCheqe, i)
   txtTotCash.TabIndex = i: i = i + 1: txtTotCash.InputStyle = eNormal: txtTotCash.alignment = vbRightJustify: txtTotCash.MaxLength = 0

   Call SetCtrlProperty(cboRvChequeType, i)
   Call SetCtrlProperty(cboBank, i)
   Call SetSmartTextBoxProperty(txtRvChequeBrance, i, , , 50)
   Call SetSmartTextBoxProperty(txtRvChequeNo, i, , eNumberOnly, 8, Align_Left)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   txtTotCheque.TabIndex = i: i = i + 1: txtTotCheque.InputStyle = eNormal: txtTotCheque.alignment = vbRightJustify: txtTotCheque.MaxLength = 0
   Call SetSmartTextBoxProperty(txtDispenserName, i, , , 250)
     
   Call OnOptFatChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub


Public Sub UnloadControl()
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mArrayBank = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set mClsJourna = Nothing
   Set mClsRenter = Nothing


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadControl")
   err.Raise gErrhandler.LastErrNo, "UnloadControl", gErrhandler.LastErrMsg
End Sub

Public Function Rebine(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not A2_GetFatalityReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT
   
   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function
Private Function ValidateFatTypeI() As Boolean
On Error GoTo ErrHandle
   Dim Index As Long
   
   Index = FAT_TYPE_I
   

   If Not AccValidate_Lengh(txtDebtorName(Index).Text, "ชื่อลูกหนี้ ", 1, 100, True) Then
      mLock.UnlockUI
      If txtDebtorName(Index).Enabled Then txtDebtorName(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date_FromTo(txtIndeptedDate.Text, ThaiDate(mRcpDate), "วันที่ตั้งหนี้", "วันที่(ใบเสร็จ) ", True) Then
      RaiseEvent InvlidPrecondition("mskDate")
      GoTo BEFORE_EXIT
   End If
   If StrToDbl(txtTotalPayAmt(Index).Text) <= 0 Then
      MsgBox "กรุณาเลือกรายการที่ต้องการชำระ อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
      If grdData.Enabled Then grdData.SetFocus
      grdData.COL = 1
      GoTo BEFORE_EXIT
   End If
   ValidateFatTypeI = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFatTypeI")
   err.Raise gErrhandler.LastErrNo, "ValidateFatTypeI", gErrhandler.LastErrMsg
End Function
Private Function ValidateFatTypeP() As Boolean
On Error GoTo ErrHandle
   Dim Index As Long
   
   Index = FAT_TYPE_P
   

   If Not AccValidate_Lengh(txtDebtorName(Index).Text, "ชื่อผู้ชำระ", 1, 100, True) Then
      mLock.UnlockUI
      If txtDebtorName(Index).Enabled Then txtDebtorName(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_CardID(mskCardId.Text, "เลขประจำตัวประชาชน", True) Then
      mLock.UnlockUI
      If mskCardId.Enabled Then mskCardId.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOweDocNo(Index).Text, "เลขที่หนังสือรับสภาพหนี้", 1, 50, True) Then
      mLock.UnlockUI
      If txtOweDocNo(Index).Enabled Then txtOweDocNo(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOweDocNo(Index).Text, "เลขที่หนังสือรับสภาพหนี้", 1, 50, True) Then
      mLock.UnlockUI
      If txtOweDocNo(Index).Enabled Then txtOweDocNo(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If StrToDbl(txtTotalPayAmt(Index).Text) <= 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนเงินที่ชำระ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPayAmt.Enabled Then txtPayAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateFatTypeP = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFatTypeP")
   err.Raise gErrhandler.LastErrNo, "ValidateFatTypeP", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle


   
   If optFatType(FAT_TYPE_P).value Then
      If Not ValidateFatTypeP Then GoTo BEFORE_EXIT
   Else
      If Not ValidateFatTypeI Then GoTo BEFORE_EXIT
   End If
   
   
   If optCash.value Then GoTo NEXT_STEP
   
   
   If Not AccValidate_Lengh(cboRvChequeType.Text, "ประเภทเช็ค", 1, 250, True) Then
      mLock.UnlockUI
      If cboRvChequeType.Enabled Then cboRvChequeType.SetFocus
      GoTo BEFORE_EXIT
   End If
   cboBank.listindex = GetListIndexByText(cboBank)
   If Not AccValidate_Lengh(cboBank.Text, "เช็คธนาคาร", 1, 250, True) Then
      mLock.UnlockUI
      cboBank.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRvChequeBrance.Text, "สาขา", 1, 50, True) Then
      mLock.UnlockUI
      txtRvChequeBrance.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtRvChequeNo.Text, "เลขที่เช็ค", 7, 8, True) Then
      mLock.UnlockUI
      txtRvChequeNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate.Text, "ลงวันที่", True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
NEXT_STEP:
   If Not AccValidate_Lengh(txtDispenserName.Text, "ได้รับเงินจาก", 1, 250, True) Then
      mLock.UnlockUI
      txtDispenserName.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
   



Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CLearCashField()
On Error GoTo ErrHandle
   txtTotCash.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearCashField")
   err.Raise gErrhandler.LastErrNo, "CLearCashField", gErrhandler.LastErrMsg
End Sub

Private Sub CLearChequeField()
On Error GoTo ErrHandle
   cboRvChequeType.listindex = -1
   cboBank.listindex = -1
   txtRvChequeBrance.Text = ""
   txtRvChequeNo.Text = ""
   mskDate.Text = ClearMskEd(mskDate)
   txtTotCheque.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearChequeField")
   err.Raise gErrhandler.LastErrNo, "CLearChequeField", gErrhandler.LastErrMsg
End Sub

Private Function ShowLookUPAcc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim sPayType As String

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   End If
   
   Set mClsJourna = New clsAccJournal
   
   Call mClsJourna.Initialize(A2_LstReceiptJR)
   Call mClsJourna.AddHeader(mBudgetYear, gUser.ORG_ID, mRcpDate, "", "EF18")
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FAT_TYPE", mFatType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim$(txtOweDocNo(GetIndex).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtTotalPayAmt(GetIndex).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   
   If Trim$(txtIndeptedDate.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(Trim$(txtIndeptedDate.Text))) Then GoTo BEFORE_EXIT
   End If
      
   If Not mClsJourna.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT
   
   If Not mClsJourna.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   
   ShowLookUPAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUPAcc")
   err.Raise gErrhandler.LastErrNo, "ShowLookUPAcc", gErrhandler.LastErrMsg
End Function

Private Sub OnMoneyChange()
On Error GoTo ErrHandle
   If optCash.value Then
      txtTotCash.Text = txtTotalPayAmt(GetIndex).Text
   ElseIf optCheqe.value Then
      txtTotCheque.Text = txtTotalPayAmt(GetIndex).Text
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnMoneyChange")
   err.Raise gErrhandler.LastErrNo, "OnMoneyChange", gErrhandler.LastErrMsg
End Sub
   

Private Function GetIndex() As Long
On Error GoTo ErrHandle
   
   If optFatType(FAT_TYPE_I).value Then
      GetIndex = FAT_TYPE_I
   ElseIf optFatType(FAT_TYPE_P).value Then
      GetIndex = FAT_TYPE_P
   End If
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetIndex")
   err.Raise gErrhandler.LastErrNo, "GetIndex", gErrhandler.LastErrMsg
End Function



Private Function A2_GetFatalityDebtorForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sAddr As OrgAddressType
   Dim cls As clsPipeData
   Dim rowCount As Long
   Dim i As Long
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ID", txtDebtorName(GetIndex).tag) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_GetFatalityDebtorForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblDebtorName(GetIndex).Caption) Then GoTo BEFORE_EXIT
   
   txtDebtorName(GetIndex).Text = gSaSc.SASDGetValue(rcode, "DEBTOR_NAME")
   txtDebtorName(GetIndex).tag = gSaSc.SASDGetValue(rcode, "DEBTOR_ID")
   cmdDebtorName(GetIndex).tag = gSaSc.SASDGetValue(rcode, "CARD_ID")
   txtOweDocNo(GetIndex).Text = gSaSc.SASDGetValue(rcode, "OWE_DOC_NO")
      
   txtIndeptedDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "INDEBTED_DATE"))
   txtInstalmentDocNo.Text = gSaSc.SASDGetValue(rcode, "INSTALMENT_DOC_NO")
   txtPeriodQty.Text = gSaSc.SASDGetValue(rcode, "PERIOD_QTY")
   txtOweAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "OWE_AMT"))
   txtPayMonthamt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "PAY_MONTH_AMT"))
   txtMaxPaySeq.Text = Format_Money(gSaSc.SASDGetValue(rcode, "MAX_PAY_SEQ_NO"), 0)
   txtMaxPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "MAX_PAY_AMT"))
   txtRemainAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_AMT"))
   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)

   Call cls.SetValue(COL.PAY_SEQ_NO, "PAY_SEQ_NO")
   Call cls.SetValue(COL.PAY_AMT, "PAY_AMT")
   Call cls.SetValue(COL.DEB_D_ID, "DEB_D_ID")
   Call cls.SetValue(COL.PAY_MONTH, "PAY_MONTH")
   Call cls.SetValue(COL.PAY_YEAR, "PAY_YEAR")
   For i = 0 To rowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.CHK) = vbUnchecked
      pData(COL.PAY_SEQ_NO) = cls.GetValue(COL.PAY_SEQ_NO)
      pData(COL.PAY_AMT) = Format_Money(cls.GetValue(COL.PAY_AMT))
      pData(COL.DEB_D_ID) = cls.GetValue(COL.DEB_D_ID)
      pData(COL.PAY_MONTH) = cls.GetValue(COL.PAY_MONTH)
      pData(COL.PAY_YEAR) = cls.GetValue(COL.PAY_YEAR)
      pData(COL.PAY_MONTH_YEAR) = LongMonthTH(val(pData(COL.PAY_MONTH))) & " " & pData(COL.PAY_YEAR)
      mCArray.Add pData
   Next i

   Call OnMoneyChange
   
   A2_GetFatalityDebtorForRcp = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetFatalityDebtorForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_GetFatalityDebtorForRcp", gErrhandler.LastErrMsg
End Function

Private Function AddVar_Ins(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sPayType As String
   Dim sRvChequeType As String
   Dim sFatType As String
   Dim i As Long
   Dim count As Long
'รูปแบบการชำระ
'CS = เงินสด
'CQ = เช็ค
'TF = เงินโอน

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   End If
'SEND_FLAG สถานะการนำส่ง / นำฝาก
'r = รอนำส่ง / นำฝาก
's = นำส่ง / นำฝากแล้ว
'n = ไม่ต้องนำส่ง
   Select Case cboRvChequeType.listindex
      Case 0: sRvChequeType = "I"
      Case 1: sRvChequeType = "O"
      Case 2: sRvChequeType = "T"
   End Select

' ประเภทเช็ค
'i = เช็คที่สั่งจ่ายกรมฯ
'O = เช็คที่ไม่ได้สั่งจ่ายกรมฯ
'T = เช็คเงินโอน
   
   If GetIndex = FAT_TYPE_I Then
      sFatType = "I"
   ElseIf GetIndex = FAT_TYPE_P Then
      sFatType = "P"
   End If



   'Input Header เอาไว้ส่งให้ function acc_insert_receipt
   cboBank.listindex = GetListIndexByText(cboBank)
   
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_BUDGET_YEAR", mDocBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtTotalPayAmt(GetIndex).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_VAT_AMT", Unformat_Money("0.00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT

   'Input Cheque
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_TYPE", sRvChequeType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_NO", Trim$(txtRvChequeNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_BRANCE", Trim$(txtRvChequeBrance.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "FAT_TYPE", sFatType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_NAME", Trim$(txtDebtorName(GetIndex).Text)) Then GoTo BEFORE_EXIT
   If GetIndex = FAT_TYPE_P Then
      If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", UnFormat_CardID(mskCardId.Text)) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", cmdDebtorName(GetIndex).tag) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ID", txtDebtorName(GetIndex).tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWE_DOC_NO", Trim$(txtOweDocNo(GetIndex).Text)) Then GoTo BEFORE_EXIT
      
      
   count = 0
   
   For i = 1 To mCArray.ItemCount
      If val(mCArray(i, COL.CHK)) = 0 Then GoTo NEXT_LOOP
      If Not SASDAddVar_Array(gSaSc, pSASD, "DEB_D_ID", mCArray(i, COL.DEB_D_ID), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_AMT", Unformat_Money(mCArray(i, COL.PAY_AMT)), count) Then GoTo BEFORE_EXIT
      count = count + 1
NEXT_LOOP:
   Next i
      
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", count) Then GoTo BEFORE_EXIT
  
   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   AddVar_Ins = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

Public Function A2_InsFatalityReceipt(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   
   If Not ShowLookUPAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsFatalityReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")
   
   A2_InsFatalityReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsFatalityReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsFatalityReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_GetFatalityReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim row As Long
   Dim rvChqType As String
   Dim sAddr As OrgAddressType
   Dim sFatType As String
   Dim rowCount As Long
   Dim cls As clsPipeData
   Dim bankName As String
   Dim i As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetFatalityReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   
   sFatType = gSaSc.SASDGetValue(rcode, "FAT_TYPE")
   
   If sFatType = "P" Then
      optFatType(FAT_TYPE_P).value = True
   ElseIf sFatType = "I" Then
      optFatType(FAT_TYPE_I).value = True
   End If
   
   Call OnOptFatChange
   
   txtDebtorName(GetIndex).Text = gSaSc.SASDGetValue(rcode, "DEBTOR_NAME")
   txtDebtorName(GetIndex).tag = gSaSc.SASDGetValue(rcode, "DEBTOR_ID")
   mskCardId.Text = Format_CardID(gSaSc.SASDGetValue(rcode, "CARD_ID"))
   txtOweDocNo(GetIndex).Text = gSaSc.SASDGetValue(rcode, "OWE_DOC_NO")
   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
   txtVatAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_VAT_AMT"))
   txtInstalmentDocNo.Text = gSaSc.SASDGetValue(rcode, "INSTALMENT_DOC_NO")
   txtPeriodQty.Text = gSaSc.SASDGetValue(rcode, "PERIOD_QTY")
   txtOweAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "OWE_AMT"))
   txtPayMonthamt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "PAY_MONTH_AMT"))
   txtMaxPaySeq.Text = Format_Money(gSaSc.SASDGetValue(rcode, "MAX_PAY_SEQ_NO"), 0)
   txtMaxPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "MAX_PAY_AMT"))
   txtTotalPayAmt(FAT_TYPE_I).Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
   txtRemainAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_AMT"))
   txtIndeptedDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "INDEBTED_DATE"))
   
   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   If rowCount <= 0 Then GoTo NEXT_STEP
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)

   Call cls.SetValue(COL.PAY_SEQ_NO, "PAY_SEQ_NO")
   Call cls.SetValue(COL.PAY_AMT, "PAY_AMT")
   Call cls.SetValue(COL.DEB_D_ID, "DEB_D_ID")
   Call cls.SetValue(COL.PAY_MONTH, "PAY_MONTH")
   Call cls.SetValue(COL.PAY_YEAR, "PAY_YEAR")
   For i = 0 To rowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.CHK) = vbChecked
      pData(COL.PAY_SEQ_NO) = cls.GetValue(COL.PAY_SEQ_NO)
      pData(COL.PAY_AMT) = Format_Money(cls.GetValue(COL.PAY_AMT))
      pData(COL.DEB_D_ID) = cls.GetValue(COL.DEB_D_ID)
      pData(COL.PAY_MONTH) = cls.GetValue(COL.PAY_MONTH)
      pData(COL.PAY_YEAR) = cls.GetValue(COL.PAY_YEAR)
      pData(COL.PAY_MONTH_YEAR) = LongMonthTH(val(pData(COL.PAY_MONTH))) & " " & pData(COL.PAY_YEAR)
      mCArray.Add pData
   Next i
NEXT_STEP:
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mPayType = gSaSc.SASDGetValue(rcode, "PAY_TYPE")
   If mPayType = "CS" Then
      optCash.value = True
      Call CLearChequeField
   ElseIf mPayType = "CQ" Then
      optCheqe.value = True
      Call CLearCashField
   ElseIf mPayType = "TF" Then
      cboRvChequeType.Text = "เงินโอน"
      optCheqe.value = True
      Call CLearCashField
   End If
   
   
   txtRvChequeNo.Text = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_NO")
   mskDate.Text = IIf(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE")), gConstMskDate)
   
   bankName = gSaSc.SASDGetValue(rcode, "BANK_NAME")
   If bankName <> "" Then cboBank.Text = bankName
   
'   cboBank.Text = gSaSc.SASDGetValue(rcode, "BANK_NAME")
   cboBank.tag = gSaSc.SASDGetValue(rcode, "BANK_ID")
   txtRvChequeBrance.Text = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_BRANCH")
   rvChqType = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_TYPE")
      
   If rvChqType = "I" Then
      cboRvChequeType.Text = "เช็คที่สั่งจ่ายคลัง"
   ElseIf rvChqType = "O" Then
      cboRvChequeType.Text = "เช็คต่างธนาคาร / สาขา"
   ElseIf rvChqType = "T" Then
      cboRvChequeType.Text = "เงินโอน"
   End If
   txtDispenserName.Text = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")
   
   Call OnMoneyChange
   A2_GetFatalityReceipt = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetFatalityReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetFatalityReceipt", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long, m_ColCount_Frame4 As Long
Dim m_GXColumns() As GXColumn, m_GXColumns_Frame4() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexText, jgexEditNone, "งวดที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexText, jgexEditNone, "เดือน / ปี", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
   
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns_Frame4, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

