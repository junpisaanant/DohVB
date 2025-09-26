VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS307 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   30
      TabIndex        =   80
      Top             =   6705
      Width           =   2025
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   6705
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   1
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraCashed 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกข้อมูลวันที่เบิกเงินจากเช็ค"
         Height          =   700
         Left            =   6750
         TabIndex        =   44
         Top             =   4950
         Width           =   4860
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   5
            Left            =   2685
            Style           =   1  'Graphical
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin VB.CheckBox chkCashed 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เบิกเงิน"
            Height          =   255
            Left            =   300
            TabIndex        =   46
            Top             =   270
            Width           =   1245
         End
         Begin VB.CommandButton cmdCashed 
            Caption         =   "บันทึกการเบิกเงิน"
            Height          =   345
            Left            =   3120
            TabIndex        =   45
            Top             =   210
            Width           =   1545
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   5
            Left            =   1560
            TabIndex        =   48
            Top             =   240
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
      End
      Begin VB.Frame fraCancel 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกข้อมูลการยกเลิกเช็ค"
         Height          =   1005
         Left            =   90
         TabIndex        =   39
         Top             =   5655
         Width           =   11520
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   8
            Left            =   9375
            Style           =   1  'Graphical
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin VB.OptionButton optCancelType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อื่นๆ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   6375
            TabIndex        =   76
            Top             =   240
            Value           =   -1  'True
            Width           =   765
         End
         Begin VB.OptionButton optCancelType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สูญหาย"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   1710
            TabIndex        =   75
            Top             =   240
            Width           =   885
         End
         Begin VB.OptionButton optCancelType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ไม่มารับภายในกำหนดเวลา"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   3975
            TabIndex        =   74
            Top             =   240
            Width           =   2235
         End
         Begin VB.OptionButton optCancelType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมดอายุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   2835
            TabIndex        =   73
            Top             =   240
            Width           =   945
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "บันทึกการยกเลิก"
            Height          =   345
            Left            =   9780
            TabIndex        =   40
            Top             =   540
            Width           =   1545
         End
         Begin EMS.SmartTextBox txtCancelRemark 
            Height          =   315
            Left            =   1650
            TabIndex        =   41
            Top             =   570
            Width           =   8025
            _ExtentX        =   14155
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   8
            Left            =   8250
            TabIndex        =   79
            Top             =   180
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ยกเลิก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   5
            Left            =   7380
            TabIndex        =   78
            Top             =   240
            Width           =   795
         End
         Begin VB.Label lblCancelType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สาเหตุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1125
            TabIndex        =   43
            Top             =   240
            Width           =   450
         End
         Begin VB.Label lblCancelRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุการยกเลิก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   42
            Top             =   570
            Width           =   1425
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1485
         Left            =   90
         TabIndex        =   13
         Top             =   120
         Width           =   11520
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   4185
            Style           =   2  'Dropdown List
            TabIndex        =   51
            Top             =   1020
            Width           =   1695
         End
         Begin VB.ComboBox cboStage 
            Height          =   315
            Left            =   1035
            Style           =   2  'Dropdown List
            TabIndex        =   50
            Top             =   1020
            Width           =   1935
         End
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            ItemData        =   "frmACCS307.frx":0000
            Left            =   1035
            List            =   "frmACCS307.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   38
            Top             =   630
            Width           =   4845
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   315
            Left            =   10260
            TabIndex        =   18
            Top             =   600
            Width           =   1100
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7920
            Style           =   1  'Graphical
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9720
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   315
            Left            =   10260
            TabIndex        =   15
            Top             =   255
            Width           =   1100
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   1725
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   6795
            TabIndex        =   19
            Top             =   630
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   8595
            TabIndex        =   20
            Top             =   630
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2130
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   225
            Width           =   3720
            _ExtentX        =   6562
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   1035
            TabIndex        =   22
            Top             =   225
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtChequeNoFrom 
            Height          =   315
            Left            =   6795
            TabIndex        =   29
            Top             =   225
            Width           =   1500
            _ExtentX        =   2646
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
         Begin EMS.SmartTextBox txtChequeNoTo 
            Height          =   315
            Left            =   8595
            TabIndex        =   30
            Top             =   225
            Width           =   1500
            _ExtentX        =   2646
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
         Begin EMS.SmartTextBox txtChequeAmtFrom 
            Height          =   315
            Left            =   6795
            TabIndex        =   31
            Top             =   1020
            Width           =   1500
            _ExtentX        =   2646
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
         Begin EMS.SmartTextBox txtChequeAmtTo 
            Height          =   315
            Left            =   8595
            TabIndex        =   32
            Top             =   1020
            Width           =   1500
            _ExtentX        =   2646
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
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3660
            TabIndex        =   49
            Top             =   1080
            Width           =   465
         End
         Begin VB.Label lblChequeAmtFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5970
            TabIndex        =   36
            Top             =   1020
            Width           =   765
         End
         Begin VB.Label lblChequeNoFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6090
            TabIndex        =   35
            Top             =   225
            Width           =   645
         End
         Begin VB.Label lblChequeNoTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8355
            TabIndex        =   34
            Top             =   225
            Width           =   180
         End
         Begin VB.Label lblChequeAmtTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8355
            TabIndex        =   33
            Top             =   1020
            Width           =   180
         End
         Begin VB.Label lblBookBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บัญชีธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   75
            TabIndex        =   28
            Top             =   660
            Width           =   900
         End
         Begin VB.Label lblStage 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   26
            Top             =   1080
            Width           =   525
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   8355
            TabIndex        =   25
            Top             =   630
            Width           =   180
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   285
            TabIndex        =   24
            Top             =   225
            Width           =   690
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   6135
            TabIndex        =   23
            Top             =   630
            Width           =   600
         End
      End
      Begin VB.Frame fraPaid 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกวันที่จ่ายเช็ค"
         Height          =   1065
         Left            =   90
         TabIndex        =   7
         Top             =   3900
         Width           =   11520
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   7
            Left            =   9120
            Style           =   1  'Graphical
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   7215
            Style           =   1  'Graphical
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.ComboBox cboSellerReceiptType 
            Height          =   315
            Left            =   4980
            Style           =   2  'Dropdown List
            TabIndex        =   54
            Top             =   240
            Width           =   2715
         End
         Begin VB.CheckBox chkPaid 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จ่ายเช็ค"
            Height          =   315
            Left            =   300
            TabIndex        =   53
            Top             =   270
            Width           =   915
         End
         Begin VB.CommandButton cmdPaid 
            Caption         =   "บันทึกการจ่ายเช็ค"
            Height          =   345
            Left            =   9810
            TabIndex        =   37
            Top             =   390
            Width           =   1545
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   2760
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   1635
            TabIndex        =   9
            Top             =   240
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSellerReceiptNo 
            Height          =   315
            Left            =   1635
            TabIndex        =   10
            Top             =   630
            Width           =   3375
            _ExtentX        =   5953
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   4
            Left            =   6090
            TabIndex        =   57
            Top             =   600
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   7
            Left            =   8010
            TabIndex        =   71
            Top             =   600
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   7680
            TabIndex        =   70
            Top             =   660
            Width           =   225
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบเสร็จ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   4
            Left            =   5160
            TabIndex        =   58
            Top             =   660
            Width           =   855
         End
         Begin VB.Label lblSellerReceiptType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทใบเสร็จ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3810
            TabIndex        =   55
            Top             =   300
            Width           =   1095
         End
         Begin VB.Label lblSellerReceiptNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   11
            Top             =   660
            Width           =   1365
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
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
            Index           =   3
            Left            =   1230
            TabIndex        =   12
            Top             =   300
            Width           =   315
         End
      End
      Begin VB.Frame fraSigned 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกวันที่ลงนาม"
         Height          =   765
         Left            =   90
         TabIndex        =   2
         Top             =   3150
         Width           =   11520
         Begin EMS.ComboSelect cboCoSignName 
            Height          =   315
            Left            =   7230
            TabIndex        =   68
            Top             =   240
            Width           =   2565
            _ExtentX        =   4524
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
            RoleName        =   "ผู้ร่วมสั่งจ่าย"
         End
         Begin EMS.ComboSelect cboSignName 
            Height          =   315
            Left            =   3690
            TabIndex        =   67
            Top             =   240
            Width           =   2565
            _ExtentX        =   4524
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
            RoleName        =   "ผู้สั่งจ่าย"
         End
         Begin VB.CheckBox chkSigned 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงนาม"
            Height          =   315
            Left            =   300
            TabIndex        =   52
            Top             =   240
            Width           =   765
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   2610
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton cmdSigned 
            Caption         =   "บันทึกการลงนาม"
            Height          =   345
            Left            =   9810
            TabIndex        =   3
            Top             =   210
            Width           =   1545
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   1485
            TabIndex        =   5
            Top             =   240
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblCoSignName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ร่วมสั่งจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   7
            Left            =   6315
            TabIndex        =   69
            Top             =   330
            Width           =   825
         End
         Begin VB.Label lblSignName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สั่งจ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3105
            TabIndex        =   66
            Top             =   300
            Width           =   540
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   1095
            TabIndex        =   6
            Top             =   300
            Width           =   345
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1455
         Left            =   90
         TabIndex        =   27
         Top             =   1680
         Width           =   11520
         _ExtentX        =   20320
         _ExtentY        =   2566
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS307.frx":0004
         FormatStyle(2)  =   "frmACCS307.frx":0160
         FormatStyle(3)  =   "frmACCS307.frx":0210
         FormatStyle(4)  =   "frmACCS307.frx":02C4
         FormatStyle(5)  =   "frmACCS307.frx":039C
         FormatStyle(6)  =   "frmACCS307.frx":0454
         ImageCount      =   0
         PrinterProperties=   "frmACCS307.frx":0534
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกจ่ายเงินในระบบ GFMIS (ขจ.05)"
         Height          =   700
         Left            =   90
         TabIndex        =   59
         Top             =   4950
         Width           =   6600
         Begin VB.CommandButton cmdSAPR3 
            Caption         =   "บันทึกการจ่ายเงิน"
            Height          =   345
            Left            =   4950
            TabIndex        =   62
            Top             =   210
            Width           =   1545
         End
         Begin VB.CheckBox chkSAPR3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ SAP R/3"
            Height          =   255
            Left            =   240
            TabIndex        =   61
            Top             =   270
            Width           =   1395
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   6
            Left            =   4545
            Style           =   1  'Graphical
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   6
            Left            =   3420
            TabIndex        =   63
            Top             =   240
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSAPR3 
            Height          =   315
            Left            =   1650
            TabIndex        =   65
            Top             =   240
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999999999
            MaxLength       =   10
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   6
            Left            =   3060
            TabIndex        =   64
            Top             =   300
            Width           =   315
         End
      End
   End
End
Attribute VB_Name = "frmACCS307"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS307"
Private Const SCREEN_ID = "ACCS307"
Private Const TITLE_NAME = "ปรับปรุงสถานะเช็ค"

Private Enum GCOL
   C_CHEQUE_DATE
   C_CHEQUE_NO
   C_PAYEE
   C_CHEQUE_AMT
   C_REQ_NO
   C_SIGNED_DATE
   C_PAY_DATE
   C_SELLER_RECEIPT_NO
   C_CASHED_DATE
   C_SAP_R3_NO
   C_GFMIS_PAY_DATE
   C_STATUS_DESC
   C_CHEQUE_ID
   C_SELLER_RECEIPT_TYPE
   C_SELLER_RECEIPT_DATE
   C_CANCEL_TYPE
   C_CANCEL_REMARK
   C_STATUS
   C_RECEIVE_ID
   C_REQ_REF
   C_CREATE_NAME
   C_REF_REQ_FLAG
   C_REF_CHEQUE_FLAG
   C_BORROW_FLAG
   C_SIGN_NAME
   C_CO_SIGN_NAME
   C_SELLER_RECEIPT_DATE_TO
   C_REQUIRE_FLAG
   C_CANCEL_PAY_FLAG
   C_CANCEL_DATE
   C_COUNT
End Enum

Private Enum GCOL_JR
   C_JR_JOURNAL_DESC
   C_JR_EF_TYPE
   C_JR_BUDGET_YEAR
   C_JR_ACC_ID
   C_JR_JR_FLAG
   C_JR_JR_AMT
   C_JR_COUNT
End Enum

Private Const CA_CHEQUE_DATE_FROM = 0
Private Const CA_CHEQUE_DATE_TO = 1
Private Const CA_SIGNED_DATE = 2
Private Const CA_PAID_DATE = 3
Private Const CA_SELLER_RECEIPT_DATE = 4
Private Const CA_SELLER_RECEIPT_DATE_TO = 7
Private Const CA_CASHED_DATE = 5
Private Const CA_SAPR3_DATE = 6
Private Const CA_CANCEL_DATE = 8
Private Const CA_CANCEL_TYPE_1 = 0
Private Const CA_CANCEL_TYPE_2 = 1
Private Const CA_CANCEL_TYPE_3 = 2
Private Const CA_CANCEL_TYPE_4 = 3

Private Const OPT_SIGNED = 1
Private Const OPT_PAID = 2
Private Const OPT_CASHED = 3
Private Const OPT_CANCEL = 4
Private Const OPT_GFMIS_PAY = 5

Private Const SVO_SIGNED = "S"
Private Const SVO_PAID = "P"
Private Const SVO_CASHED = "H"
Private Const SVO_CANCEL = "X"
Private Const SVO_GFMIS_PAY = "G"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mcArrayBookBank As CgrdArray
Private mCArrayJournal As CgrdArray

Private mClsJournal As clsAccJournal

Private Sub chkSAPR3_Click()
On Error GoTo ErrHandle
   
   If chkSAPR3.value = CHK_TRUE Then
      Call FillDetail(OPT_PAID)
      Call SetDetailSubMode(OPT_PAID, True, True)
      Call FillDetail(OPT_GFMIS_PAY, False)
      Call SetDetailSubMode(OPT_GFMIS_PAY, False, True)
      Call ClearDetail(OPT_CASHED)
      If Len(mCArray(grdData.Row, GCOL.C_GFMIS_PAY_DATE)) <> 0 Then
         Call SetDetailSubMode(OPT_CASHED, False, True)
      Else
         Call SetDetailSubMode(OPT_CASHED, True, False)
      End If
   Else
      Call FillDetail(OPT_PAID)
      If Len(mCArray(grdData.Row, GCOL.C_GFMIS_PAY_DATE)) <> 0 Then
         Call SetDetailSubMode(OPT_PAID, True, True)
      Else
         Call SetDetailSubMode(OPT_PAID, False, True)
      End If
      Call ClearDetail(OPT_GFMIS_PAY)
      Call SetDetailSubMode(OPT_GFMIS_PAY, False, False)
      Call ClearDetail(OPT_CASHED)
      Call SetDetailSubMode(OPT_CASHED, True, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSAPR3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A106"
         frm2.P_DOC_ID = mCArray(grdData.Row, GCOL.C_CHEQUE_ID)
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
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

Private Sub cmdSAPR3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   
   If Not ValidateDetail(OPT_GFMIS_PAY) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdateChequeStatus(OPT_GFMIS_PAY) Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListCheque(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSAPR3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
   cmdDetail.Visible = False
   cmdDetail.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListCheque Then
      GoTo BEFORE_EXIT
   End If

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   Call ClearDetail
   Call SetDetailMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSigned_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   
   If Not ValidateDetail(OPT_SIGNED) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdateChequeStatus(OPT_SIGNED) Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListCheque(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSigned_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPaid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   
   If Not ValidateDetail(OPT_PAID) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkPaid.value = CHK_TRUE Then
      If Not LookUpAccJournal Then
         GoTo BEFORE_EXIT
      End If
' ถ้าเป็น withdraw
'      If mCArray(grdData.row, GCOL.C_REQ_REF) <> "3" Then
'         If Not LookUpAccJournal Then
'            GoTo BEFORE_EXIT
'         End If
'      End If
   End If
   
   If Not UpdateChequeStatus(OPT_PAID) Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListCheque(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPaid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCashed_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   
   If Not ValidateDetail(OPT_CASHED) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdateChequeStatus(OPT_CASHED) Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListCheque(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCashed_Click")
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
   
   Dim intCurrentRow As Integer
   
   If Not ValidateDetail(OPT_CANCEL) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
      If mCArray(grdData.Row, GCOL.C_REQ_REF) <> "3" Then
         If Not LookUpAccJournal(True) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not UpdateChequeStatus(OPT_CANCEL) Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.Row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListCheque(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.Row = intCurrentRow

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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag, , False)
   If cboBookBank.ListCount = 0 Then
      cboBookBank.Enabled = False
   Else
      cboBookBank.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboBookBank_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStage_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStage_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCashed_Click()
On Error GoTo ErrHandle
   
   If chkCashed.value = CHK_TRUE Then
      Call FillDetail(OPT_PAID)
      Call SetDetailSubMode(OPT_PAID, True, True)
      Call FillDetail(OPT_CASHED, False)
      Call SetDetailSubMode(OPT_CASHED, False, True)
      Call FillDetail(OPT_GFMIS_PAY)
      Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)

   Else
      Call FillDetail(OPT_PAID)
      If Len(mCArray(grdData.Row, GCOL.C_REQ_NO)) <> 0 Then
         Call SetDetailSubMode(OPT_PAID, True, False)
      Else
         If Len(mCArray(grdData.Row, GCOL.C_CASHED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_PAID, False, False)
         Else
            Call SetDetailSubMode(OPT_PAID, False, True)
         End If
      End If
      Call FillDetail(OPT_GFMIS_PAY)
      If Len(mCArray(grdData.Row, GCOL.C_REQ_NO)) <> 0 Then
         If Len(mCArray(grdData.Row, GCOL.C_CASHED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_GFMIS_PAY, False, False)
         Else
            Call SetDetailSubMode(OPT_GFMIS_PAY, False, True)
         End If
      Else
         Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
      End If
      
      Call ClearDetail(OPT_CASHED)
      Call SetDetailSubMode(OPT_CASHED, False, False)

   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCashed_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkPaid_Click()
On Error GoTo ErrHandle
   
   If chkPaid.value = CHK_TRUE Then
      Call FillDetail(OPT_SIGNED)
      Call SetDetailSubMode(OPT_SIGNED, True, True)
      Call FillDetail(OPT_PAID, False)
      Call SetDetailSubMode(OPT_PAID, False, True)
      
      Call ClearDetail(OPT_GFMIS_PAY)
      Call ClearDetail(OPT_CASHED)
      If Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
         If (Len(mCArray(grdData.Row, GCOL.C_REQ_NO)) <> 0 Or Len(mCArray(grdData.Row, GCOL.C_RECEIVE_ID)) <> 0) Then
            Call SetDetailSubMode(OPT_GFMIS_PAY, False, True)
            Call SetDetailSubMode(OPT_CASHED, True, False)
         Else
            Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
            Call SetDetailSubMode(OPT_CASHED, False, True)
         End If
      Else
         Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
         Call SetDetailSubMode(OPT_CASHED, True, False)
      End If
      
   Else
      Call FillDetail(OPT_SIGNED)
      If Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
         Call SetDetailSubMode(OPT_SIGNED, True, True)
      Else
         Call SetDetailSubMode(OPT_SIGNED, False, True)
      End If
      Call ClearDetail(OPT_PAID)
      Call SetDetailSubMode(OPT_PAID, False, False)
      
      Call ClearDetail(OPT_GFMIS_PAY)
      Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
   
      Call ClearDetail(OPT_CASHED)
      Call SetDetailSubMode(OPT_CASHED, True, False)
      
      
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkPaid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkSigned_Click()
On Error GoTo ErrHandle
   
   If chkSigned.value = CHK_TRUE Then
      Call FillDetail(OPT_SIGNED, False)
      Call SetDetailSubMode(OPT_SIGNED, False, True)
      Call ClearDetail(OPT_PAID, True)
      If Len(mCArray(grdData.Row, GCOL.C_SIGNED_DATE)) <> 0 Then
         Call SetDetailSubMode(OPT_PAID, False, False)
      Else
         Call SetDetailSubMode(OPT_PAID, True, False)
      End If
   Else
      Call ClearDetail(OPT_SIGNED)
      Call SetDetailSubMode(OPT_SIGNED, False, False)
      Call ClearDetail(OPT_PAID)
      Call SetDetailSubMode(OPT_PAID, True, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSigned_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Call FillDetail
   
   If mskDate(3).Text = gConstMskDate Then
     cmdDetail.Visible = False
     cmdDetail.Enabled = False
  Else
     cmdDetail.Visible = True
     cmdDetail.Enabled = True
  End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case CA_CHEQUE_DATE_FROM, CA_CHEQUE_DATE_TO
         Call ClearGrid
         Call ClearDetail
      Case Else
         'Do Nothing
   End Select
   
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
   mcArrayBookBank.Clear
   cboBookBank.Clear
   cboBookBank.Enabled = False
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag, , False)
   If cboBookBank.ListCount = 0 Then
      cboBookBank.Enabled = False
   Else
      cboBookBank.Enabled = True
   End If

BEFORE_EXIT:
   Set clsOrg = Nothing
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

Private Sub txtCancelRemark_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtCancelRemark)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCancelRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeAmtFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeAmtTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoFrom_Change()
On Error GoTo ErrHandle
   
    Call ClearGrid
    Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeNoFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeNoTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSellerReceiptNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSellerReceiptNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSellerReceiptNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สั่งจ่าย", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงฎีกา", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ลงนาม", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่ายเช็ค", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เบิกเงิน", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ SAP R/3", 18, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกจ่ายเงินในระบบ GFMIS", 32, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 12, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHEQUE_ID", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SELLER_RECEIPT_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SELLER_RECEIPT_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SELLER_RECEIPT_DATE", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CASHED_DATE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CANCEL_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CANCEL_REMARK", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RECEIVE_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 150

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtChequeNoFrom.maxLength = 8
   txtChequeNoTo.maxLength = 8
   txtSellerReceiptNo.maxLength = 250
   txtCancelRemark.maxLength = 250
   txtSAPR3.maxLength = 10
   
   txtChequeAmtFrom.MaxValue = 100000000000000#
   txtChequeAmtTo.MaxValue = 100000000000000#
   
   txtChequeNoFrom.InputStyle = eNumberOnly
   txtChequeNoTo.InputStyle = eNumberOnly
   txtChequeAmtFrom.InputStyle = eCurrency
   txtChequeAmtTo.InputStyle = eCurrency
   
   txtChequeAmtFrom.alignment = vbRightJustify
   txtChequeAmtTo.alignment = vbRightJustify
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtOrgName.tabIndex = Index
   Index = Index + 1
   txtChequeNoFrom.tabIndex = Index
   Index = Index + 1
   txtChequeNoTo.tabIndex = Index
   Index = Index + 1
   cboBookBank.tabIndex = Index
   Index = Index + 1
   mskDate(CA_CHEQUE_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_CHEQUE_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_CHEQUE_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_CHEQUE_DATE_TO).tabIndex = Index
   Index = Index + 1
   cboStage.tabIndex = Index
   Index = Index + 1
   cboStatus.tabIndex = Index
   Index = Index + 1
   txtChequeAmtFrom.tabIndex = Index
   Index = Index + 1
   txtChequeAmtTo.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   chkSigned.tabIndex = Index
   Index = Index + 1
   mskDate(CA_SIGNED_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_SIGNED_DATE).tabIndex = Index
   Index = Index + 1
   cboSignName.tabIndex = Index
   Index = Index + 1
   cboCoSignName.tabIndex = Index
   Index = Index + 1
   cmdSigned.tabIndex = Index
   Index = Index + 1
   chkPaid.tabIndex = Index
   Index = Index + 1
   mskDate(CA_PAID_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_PAID_DATE).tabIndex = Index
   Index = Index + 1
   cboSellerReceiptType.tabIndex = Index
   Index = Index + 1
   txtSellerReceiptNo.tabIndex = Index
   Index = Index + 1
   mskDate(CA_SELLER_RECEIPT_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_SELLER_RECEIPT_DATE).tabIndex = Index
   Index = Index + 1
   mskDate(CA_SELLER_RECEIPT_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_SELLER_RECEIPT_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdPaid.tabIndex = Index
   Index = Index + 1
   chkSAPR3.tabIndex = Index
   Index = Index + 1
   txtSAPR3.tabIndex = Index
   Index = Index + 1
   mskDate(CA_SAPR3_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_SAPR3_DATE).tabIndex = Index
   Index = Index + 1
   cmdSAPR3.tabIndex = Index
   Index = Index + 1
   chkCashed.tabIndex = Index
   Index = Index + 1
   mskDate(CA_CASHED_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_CASHED_DATE).tabIndex = Index
   Index = Index + 1
   cmdCashed.tabIndex = Index
   Index = Index + 1
   optCancelType(CA_CANCEL_TYPE_1).tabIndex = Index
   Index = Index + 1
   optCancelType(CA_CANCEL_TYPE_2).tabIndex = Index
   Index = Index + 1
   optCancelType(CA_CANCEL_TYPE_3).tabIndex = Index
   Index = Index + 1
   optCancelType(CA_CANCEL_TYPE_4).tabIndex = Index
   Index = Index + 1
   mskDate(CA_CANCEL_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_CANCEL_DATE).tabIndex = Index
   Index = Index + 1
   txtCancelRemark.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdSigned.tag = "SAVE_RESIGN"
   cmdPaid.tag = "SAVE_PAY"
   cmdCashed.tag = "SAVE_CASHED"
   cmdCancel.tag = "SAVE_CANCEL"
   cmdSAPR3.tag = "SAVE_SAPR3"
   Call InitForm_Style(Me)
   
   Set mcArrayBookBank = New CgrdArray
   mcArrayBookBank.Init (COL_BOOK_BANK.count)
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
   mskOrgCode.Enabled = False
   cmdOrg.Enabled = False
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag, , False)
   If mcArrayBookBank.ItemCount = 0 Then
      cboBookBank.Enabled = False
   Else
      cboBookBank.Enabled = True
   End If
   
   cboStage.Clear
   cboStage.AddItem "จัดทำเช็ค"
   cboStage.AddItem "ลงนาม"
   cboStage.AddItem "จ่ายเช็ค"
   cboStage.AddItem "บันทึกจ่ายเงินในระบบ GFMIS"
   cboStage.AddItem "เบิกเงินแล้ว"
   cboStage.AddItem "ทั้งหมด"
   cboStage.listindex = 5
   
   cboStatus.Clear
   cboStatus.AddItem "ปกติ"
   cboStatus.AddItem "ยกเลิก"
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.listindex = 2
   
   cboSellerReceiptType.Clear
   cboSellerReceiptType.AddItem ""
   cboSellerReceiptType.AddItem "ใบเสร็จรับเงิน/ใบกำกับภาษี"
   cboSellerReceiptType.AddItem "ใบเสร็จรับเงิน"
   cboSellerReceiptType.listindex = 1
   
   cboSignName.Clone = gCboOfficer
   cboSignName.LockLevel = cbsOffice

   cboCoSignName.Clone = gCboOfficer
   cboCoSignName.LockLevel = cbsOffice
   
   Call SetDetailMode
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   If mskOrgCode.Enabled Then
      mskOrgCode.Text = gConstOrgFormat
      txtOrgName.Text = ""
      mskOrgCode.tag = ""
   End If
   
   txtChequeNoFrom.Text = ""
   txtChequeNoTo.Text = ""
   
   cboBookBank.listindex = -1
   
   mskDate(CA_CHEQUE_DATE_FROM).Text = gConstMskDate
   mskDate(CA_CHEQUE_DATE_TO).Text = gConstMskDate
   
   cboStage.listindex = 5
   cboStatus.listindex = 2
   
   txtChequeAmtFrom.Text = ""
   txtChequeAmtTo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   Call SetDetailMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail(Optional ByVal pOption As Integer = 0, Optional ByVal pClearChk As Boolean = False)
On Error GoTo ErrHandle
   
   Select Case pOption
      Case OPT_SIGNED
         If pClearChk Then
            chkSigned.value = CHK_FALSE
         End If
         mskDate(CA_SIGNED_DATE).Text = gConstMskDate
         cboSignName.Text = ""
         cboCoSignName.Text = ""
         
      Case OPT_PAID
         If pClearChk Then
            chkPaid.value = CHK_FALSE
         End If
         mskDate(CA_PAID_DATE).Text = gConstMskDate
         'cboSellerReceiptType.listindex = -1
         txtSellerReceiptNo.Text = ""
         mskDate(CA_SELLER_RECEIPT_DATE).Text = gConstMskDate
         mskDate(CA_SELLER_RECEIPT_DATE_TO).Text = gConstMskDate
         
      Case OPT_CASHED
         If pClearChk Then
            chkCashed.value = CHK_FALSE
         End If
         mskDate(CA_CASHED_DATE).Text = gConstMskDate
         
      Case OPT_GFMIS_PAY
         If pClearChk Then
            chkSAPR3.value = CHK_FALSE
         End If
         mskDate(CA_SAPR3_DATE).Text = gConstMskDate
         txtSAPR3.Text = ""
         
      Case OPT_CANCEL
         mskDate(CA_CANCEL_DATE).Text = gConstMskDate
         optCancelType(CA_CANCEL_TYPE_1).value = True
         txtCancelRemark.Text = ""
         
      Case Else
         chkSigned.value = CHK_FALSE
         mskDate(CA_SIGNED_DATE).Text = gConstMskDate
         cboSignName.Text = ""
         cboCoSignName.Text = ""
         
         chkPaid.value = CHK_FALSE
         mskDate(CA_PAID_DATE).Text = gConstMskDate
         cboSellerReceiptType.listindex = -1
         txtSellerReceiptNo.Text = ""
         mskDate(CA_SELLER_RECEIPT_DATE).Text = gConstMskDate
         mskDate(CA_SELLER_RECEIPT_DATE_TO).Text = gConstMskDate
         
         chkSAPR3.value = CHK_FALSE
         txtSAPR3.Text = ""
         mskDate(CA_SAPR3_DATE).Text = gConstMskDate
         
         chkCashed.value = CHK_FALSE
         mskDate(CA_CASHED_DATE).Text = gConstMskDate
         
         mskDate(CA_CANCEL_DATE).Text = gConstMskDate
         optCancelType(CA_CANCEL_TYPE_1).value = True
         txtCancelRemark.Text = ""
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail(Optional ByVal pOption As Integer = 0, Optional ByVal pFillChk As Boolean = True)
On Error GoTo ErrHandle
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case pOption
      Case OPT_SIGNED
         If Len(mCArray(grdData.Row, GCOL.C_SIGNED_DATE)) <> 0 Then
            If pFillChk Then
               chkSigned.value = CHK_TRUE
            End If
            mskDate(CA_SIGNED_DATE).Text = mCArray(grdData.Row, GCOL.C_SIGNED_DATE)
            cboSignName.Text = mCArray(grdData.Row, GCOL.C_SIGN_NAME)
            cboCoSignName.Text = mCArray(grdData.Row, GCOL.C_CO_SIGN_NAME)
         Else
            If pFillChk Then
               chkSigned.value = CHK_FALSE
            End If
            mskDate(CA_SIGNED_DATE).Text = gConstMskDate
            cboSignName.Text = ""
            cboCoSignName.Text = ""
         End If
         
      Case OPT_PAID
         If Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
            If pFillChk Then
               chkPaid.value = CHK_TRUE
            End If
            mskDate(CA_PAID_DATE).Text = mCArray(grdData.Row, GCOL.C_PAY_DATE)
            cboSellerReceiptType.listindex = DecodeSellerReceiptType(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_TYPE))
            txtSellerReceiptNo.Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_NO)
         Else
            If pFillChk Then
               chkPaid.value = CHK_FALSE
            End If
            mskDate(CA_PAID_DATE).Text = gConstMskDate
            cboSellerReceiptType.listindex = DecodeSellerReceiptType(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_TYPE))
            txtSellerReceiptNo.Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_NO)
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE)) <> 0 Then
            mskDate(CA_SELLER_RECEIPT_DATE).Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE)
         Else
            mskDate(CA_SELLER_RECEIPT_DATE).Text = gConstMskDate
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE_TO)) <> 0 Then
            mskDate(CA_SELLER_RECEIPT_DATE_TO).Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE_TO)
         Else
            mskDate(CA_SELLER_RECEIPT_DATE_TO).Text = gConstMskDate
         End If
         
      Case OPT_CASHED
         If Len(mCArray(grdData.Row, GCOL.C_CASHED_DATE)) <> 0 Then
            If pFillChk Then
               chkCashed.value = CHK_TRUE
            End If
            mskDate(CA_CASHED_DATE).Text = mCArray(grdData.Row, GCOL.C_CASHED_DATE)
         Else
            If pFillChk Then
               chkCashed.value = CHK_FALSE
            End If
            mskDate(CA_CASHED_DATE).Text = gConstMskDate
         End If
         
      Case OPT_GFMIS_PAY
         If Len(mCArray(grdData.Row, GCOL.C_SAP_R3_NO)) <> 0 Then
            If pFillChk Then
               chkSAPR3.value = CHK_TRUE
            End If
            mskDate(CA_SAPR3_DATE).Text = mCArray(grdData.Row, GCOL.C_GFMIS_PAY_DATE)
            txtSAPR3.Text = mCArray(grdData.Row, GCOL.C_SAP_R3_NO)
         Else
            If pFillChk Then
               chkSAPR3.value = CHK_FALSE
            End If
            mskDate(CA_SAPR3_DATE).Text = gConstMskDate
            txtSAPR3.Text = ""
         End If
         
      Case OPT_CANCEL
         optCancelType(CA_CANCEL_TYPE_1).value = DecodeChequeCancelType(CA_CANCEL_TYPE_1, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         optCancelType(CA_CANCEL_TYPE_2).value = DecodeChequeCancelType(CA_CANCEL_TYPE_2, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         optCancelType(CA_CANCEL_TYPE_3).value = DecodeChequeCancelType(CA_CANCEL_TYPE_3, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         optCancelType(CA_CANCEL_TYPE_4).value = DecodeChequeCancelType(CA_CANCEL_TYPE_4, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         txtCancelRemark.Text = mCArray(grdData.Row, GCOL.C_CANCEL_REMARK)
         mskDate(CA_CANCEL_DATE).Text = mCArray(grdData.Row, GCOL.C_CANCEL_DATE)
         
      Case Else
         If Len(mCArray(grdData.Row, GCOL.C_SIGNED_DATE)) <> 0 Then
            chkSigned.value = CHK_TRUE
            mskDate(CA_SIGNED_DATE).Text = mCArray(grdData.Row, GCOL.C_SIGNED_DATE)
            cboSignName.Text = mCArray(grdData.Row, GCOL.C_SIGN_NAME)
            cboCoSignName.Text = mCArray(grdData.Row, GCOL.C_CO_SIGN_NAME)
         Else
            chkSigned.value = CHK_FALSE
            mskDate(CA_SIGNED_DATE).Text = gConstMskDate
            cboSignName.Text = ""
            cboCoSignName.Text = ""
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
            chkPaid.value = CHK_TRUE
            mskDate(CA_PAID_DATE).Text = mCArray(grdData.Row, GCOL.C_PAY_DATE)
            cboSellerReceiptType.listindex = DecodeSellerReceiptType(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_TYPE))
            txtSellerReceiptNo.Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_NO)
         Else
            chkPaid.value = CHK_FALSE
            mskDate(CA_PAID_DATE).Text = gConstMskDate
            cboSellerReceiptType.listindex = DecodeSellerReceiptType(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_TYPE))
            txtSellerReceiptNo.Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_NO)
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE)) <> 0 Then
            mskDate(CA_SELLER_RECEIPT_DATE).Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE)
         Else
            mskDate(CA_SELLER_RECEIPT_DATE).Text = gConstMskDate
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE_TO)) <> 0 Then
            mskDate(CA_SELLER_RECEIPT_DATE_TO).Text = mCArray(grdData.Row, GCOL.C_SELLER_RECEIPT_DATE_TO)
         Else
            mskDate(CA_SELLER_RECEIPT_DATE_TO).Text = gConstMskDate
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_GFMIS_PAY_DATE)) <> 0 Then
            chkSAPR3.value = CHK_TRUE
            mskDate(CA_SAPR3_DATE).Text = mCArray(grdData.Row, GCOL.C_GFMIS_PAY_DATE)
            txtSAPR3.Text = mCArray(grdData.Row, GCOL.C_SAP_R3_NO)
         Else
            chkSAPR3.value = CHK_FALSE
            mskDate(CA_SAPR3_DATE).Text = gConstMskDate
            txtSAPR3.Text = ""
         End If
         
         If Len(mCArray(grdData.Row, GCOL.C_CASHED_DATE)) <> 0 Then
            chkCashed.value = CHK_TRUE
            mskDate(CA_CASHED_DATE).Text = mCArray(grdData.Row, GCOL.C_CASHED_DATE)
         Else
            chkCashed.value = CHK_FALSE
            mskDate(CA_CASHED_DATE).Text = gConstMskDate
         End If
         
         optCancelType(CA_CANCEL_TYPE_1).value = DecodeChequeCancelType(CA_CANCEL_TYPE_1, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         optCancelType(CA_CANCEL_TYPE_2).value = DecodeChequeCancelType(CA_CANCEL_TYPE_2, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         optCancelType(CA_CANCEL_TYPE_3).value = DecodeChequeCancelType(CA_CANCEL_TYPE_3, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         optCancelType(CA_CANCEL_TYPE_4).value = DecodeChequeCancelType(CA_CANCEL_TYPE_4, mCArray(grdData.Row, GCOL.C_CANCEL_TYPE))
         txtCancelRemark.Text = mCArray(grdData.Row, GCOL.C_CANCEL_REMARK)
         
         If mCArray(grdData.Row, GCOL.C_CANCEL_DATE) <> "" Then
            mskDate(CA_CANCEL_DATE).Text = mCArray(grdData.Row, GCOL.C_CANCEL_DATE)
         Else
            mskDate(CA_CANCEL_DATE).Text = gConstMskDate
         End If
         
         Call SetDetailMode
         
   End Select
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode()
On Error GoTo ErrHandle
   
   Select Case mCArray(grdData.Row, GCOL.C_STATUS)
      Case CHEQUE_STATUS_Y
         If Len(mCArray(grdData.Row, GCOL.C_CASHED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_SIGNED, True, True)
            Call SetDetailSubMode(OPT_PAID, True, True)
            Call SetDetailSubMode(OPT_GFMIS_PAY, True, True)
            Call SetDetailSubMode(OPT_CASHED, False, True)
            Call SetDetailSubMode(OPT_CANCEL, False, True)
         ElseIf Len(mCArray(grdData.Row, GCOL.C_GFMIS_PAY_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_SIGNED, True, True)
            Call SetDetailSubMode(OPT_PAID, True, True)
            Call SetDetailSubMode(OPT_GFMIS_PAY, False, True)
            Call SetDetailSubMode(OPT_CASHED, False, False)
            Call SetDetailSubMode(OPT_CANCEL, False, True)
         ElseIf Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_SIGNED, True, True)
            Call SetDetailSubMode(OPT_PAID, False, True)
            If Len(mCArray(grdData.Row, GCOL.C_REQ_NO)) > 0 Then
               Call SetDetailSubMode(OPT_GFMIS_PAY, False, False)
               Call SetDetailSubMode(OPT_CASHED, True, False)
            Else
               Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
               Call SetDetailSubMode(OPT_CASHED, False, False)
            End If
            Call SetDetailSubMode(OPT_CANCEL, False, True)
         ElseIf Len(mCArray(grdData.Row, GCOL.C_SIGNED_DATE)) <> 0 Then
            Call SetDetailSubMode(OPT_SIGNED, False, True)
            Call SetDetailSubMode(OPT_PAID, False, False)
            Call SetDetailSubMode(OPT_CASHED, True, False)
            Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
            Call SetDetailSubMode(OPT_CANCEL, False, True)
         Else
            Call SetDetailSubMode(OPT_SIGNED, False, False)
            Call SetDetailSubMode(OPT_PAID, True, False)
            Call SetDetailSubMode(OPT_CASHED, True, False)
            Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
            Call SetDetailSubMode(OPT_CANCEL, False, True)
         End If
         
      Case CHEQUE_STATUS_N
         Call SetDetailSubMode(OPT_SIGNED, True, IIf(chkSigned.value = CHK_TRUE, True, False))
         Call SetDetailSubMode(OPT_PAID, True, IIf(chkPaid.value = CHK_TRUE, True, False))
         Call SetDetailSubMode(OPT_GFMIS_PAY, True, IIf(chkCashed.value = CHK_TRUE, True, False))
         Call SetDetailSubMode(OPT_CASHED, True, IIf(chkCashed.value = CHK_TRUE, True, False))
         Call SetDetailSubMode(OPT_CANCEL, False, True)
      
      Case Else
         Call SetDetailSubMode(OPT_SIGNED, True, False)
         Call SetDetailSubMode(OPT_PAID, True, False)
         Call SetDetailSubMode(OPT_CASHED, True, False)
         Call SetDetailSubMode(OPT_GFMIS_PAY, True, False)
         Call SetDetailSubMode(OPT_CANCEL, True, False)
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailSubMode(ByVal pOption As Integer, ByVal pFrameLocked As Boolean, ByVal pChkEnabled As Boolean)
On Error GoTo ErrHandle
   
   Select Case pOption
      Case OPT_SIGNED
         If pChkEnabled And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y") Then
            chkSigned.Enabled = Not pFrameLocked
            lblDate(CA_SIGNED_DATE).ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            mskDate(CA_SIGNED_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_SIGNED_DATE).Enabled = Not pFrameLocked
            lblSignName.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            cboSignName.Enabled = Not pFrameLocked
            cboCoSignName.Enabled = Not pFrameLocked
            lblSignName.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            cboSignName.Enabled = Not pFrameLocked
            cboCoSignName.Enabled = Not pFrameLocked
            cmdSigned.Enabled = Not pFrameLocked And cBoolTag(cmdSigned.tag)
         Else
            chkSigned.Enabled = (Not pFrameLocked) And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y")
            lblDate(CA_SIGNED_DATE).ForeColor = CONST_TEXT_BLACK
            mskDate(CA_SIGNED_DATE).Enabled = False
            cmdDate(CA_SIGNED_DATE).Enabled = False
            lblSignName.ForeColor = CONST_TEXT_BLACK
            cboSignName.Enabled = False
            cboCoSignName.Enabled = False
            lblSignName.ForeColor = CONST_TEXT_BLACK
            cboSignName.Enabled = False
            cboCoSignName.Enabled = False
            If Len(mCArray(grdData.Row, GCOL.C_SIGNED_DATE)) <> 0 Then
               cmdSigned.Enabled = Not pFrameLocked And cBoolTag(cmdSigned.tag)
            Else
               cmdSigned.Enabled = False
            End If
         End If
         
      Case OPT_PAID
         If pChkEnabled And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y") Then
            chkPaid.Enabled = Not pFrameLocked
            lblDate(CA_PAID_DATE).ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            mskDate(CA_PAID_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_PAID_DATE).Enabled = Not pFrameLocked
            lblSellerReceiptType.ForeColor = IIf(pFrameLocked Or mCArray(grdData.Row, GCOL.C_REQ_REF) = "3" Or mCArray(grdData.Row, GCOL.C_REF_REQ_FLAG) = "P" Or mCArray(grdData.Row, GCOL.C_BORROW_FLAG) = "Y" Or mCArray(grdData.Row, GCOL.C_REF_CHEQUE_FLAG) = "0", CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            cboSellerReceiptType.Enabled = False 'Not pFrameLocked
            lblSellerReceiptNo.ForeColor = IIf(pFrameLocked Or mCArray(grdData.Row, GCOL.C_REQUIRE_FLAG) = "N", CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            txtSellerReceiptNo.Enabled = Not pFrameLocked
            lblDate(CA_SELLER_RECEIPT_DATE).ForeColor = IIf(pFrameLocked Or mCArray(grdData.Row, GCOL.C_REQUIRE_FLAG) = "N", CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            mskDate(CA_SELLER_RECEIPT_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_SELLER_RECEIPT_DATE).Enabled = Not pFrameLocked
            mskDate(CA_SELLER_RECEIPT_DATE_TO).Enabled = Not pFrameLocked
            cmdDate(CA_SELLER_RECEIPT_DATE_TO).Enabled = Not pFrameLocked
            cmdPaid.Enabled = Not pFrameLocked And cBoolTag(cmdPaid.tag)
         Else
            chkPaid.Enabled = (Not pFrameLocked) And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y")
            lblDate(CA_PAID_DATE).ForeColor = CONST_TEXT_BLACK
            mskDate(CA_PAID_DATE).Enabled = False
            cmdDate(CA_PAID_DATE).Enabled = False
            lblSellerReceiptType.ForeColor = CONST_TEXT_BLACK
            cboSellerReceiptType.Enabled = False
            lblSellerReceiptNo.ForeColor = CONST_TEXT_BLACK
            txtSellerReceiptNo.Enabled = False
            lblDate(CA_SELLER_RECEIPT_DATE).ForeColor = CONST_TEXT_BLACK
            mskDate(CA_SELLER_RECEIPT_DATE).Enabled = False
            cmdDate(CA_SELLER_RECEIPT_DATE).Enabled = False
            mskDate(CA_SELLER_RECEIPT_DATE_TO).Enabled = False
            cmdDate(CA_SELLER_RECEIPT_DATE_TO).Enabled = False
            If Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
               cmdPaid.Enabled = Not pFrameLocked And cBoolTag(cmdPaid.tag)
            Else
               cmdPaid.Enabled = False
            End If
         End If
         
      Case OPT_CASHED
         If pChkEnabled And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y") Then
            chkCashed.Enabled = Not pFrameLocked
            chkCashed.ForeColor = IIf(Not pFrameLocked And chkCashed.value, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
            mskDate(CA_CASHED_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_CASHED_DATE).Enabled = Not pFrameLocked
            cmdCashed.Enabled = Not pFrameLocked And cBoolTag(cmdCashed.tag)
         Else
            chkCashed.Enabled = (Not pFrameLocked) And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y")
            chkCashed.ForeColor = CONST_TEXT_BLACK
            mskDate(CA_CASHED_DATE).Enabled = False
            cmdDate(CA_CASHED_DATE).Enabled = False
            If Len(mCArray(grdData.Row, GCOL.C_CASHED_DATE)) <> 0 Then
               cmdCashed.Enabled = Not pFrameLocked And cBoolTag(cmdCashed.tag)
            Else
               cmdCashed.Enabled = False
            End If
         End If
         
      Case OPT_GFMIS_PAY
         If pChkEnabled And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y") Then
            chkSAPR3.Enabled = Not pFrameLocked
            chkSAPR3.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            lblDate(6).ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            mskDate(CA_SAPR3_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_SAPR3_DATE).Enabled = Not pFrameLocked
            txtSAPR3.Enabled = Not pFrameLocked
            cmdSAPR3.Enabled = Not pFrameLocked And cBoolTag(cmdSAPR3.tag)
         Else
            chkSAPR3.Enabled = (Not pFrameLocked) And (mCArray(grdData.Row, GCOL.C_STATUS) = "Y")
            chkSAPR3.ForeColor = CONST_TEXT_BLACK
            lblDate(6).ForeColor = CONST_TEXT_BLACK
            txtSAPR3.Enabled = False
            mskDate(CA_SAPR3_DATE).Enabled = False
            cmdDate(CA_SAPR3_DATE).Enabled = False
            If Len(mCArray(grdData.Row, GCOL.C_SAP_R3_NO)) <> 0 Then
               cmdSAPR3.Enabled = Not pFrameLocked And cBoolTag(cmdSAPR3.tag)
            Else
               cmdSAPR3.Enabled = False
            End If
         End If
         
      Case OPT_CANCEL
         If pChkEnabled Then
            lblCancelType.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            optCancelType(CA_CANCEL_TYPE_1).Enabled = Not pFrameLocked
            optCancelType(CA_CANCEL_TYPE_2).Enabled = Not pFrameLocked
            optCancelType(CA_CANCEL_TYPE_3).Enabled = Not pFrameLocked
            optCancelType(CA_CANCEL_TYPE_4).Enabled = Not pFrameLocked
            lblCancelRemark.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            txtCancelRemark.Enabled = Not pFrameLocked
            mskDate(CA_CANCEL_DATE).Enabled = Not pFrameLocked
            cmdDate(CA_CANCEL_DATE).Enabled = Not pFrameLocked
            cmdCancel.Enabled = Not pFrameLocked And cBoolTag(cmdCancel.tag)
         Else
            lblCancelType.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
            optCancelType(CA_CANCEL_TYPE_1).Enabled = False
            optCancelType(CA_CANCEL_TYPE_2).Enabled = False
            optCancelType(CA_CANCEL_TYPE_3).Enabled = False
            optCancelType(CA_CANCEL_TYPE_4).Enabled = False
            lblCancelRemark.ForeColor = CONST_TEXT_BLACK
            txtCancelRemark.Enabled = False
            mskDate(CA_CANCEL_DATE).Enabled = False
            cmdDate(CA_CANCEL_DATE).Enabled = False
            cmdCancel.Enabled = Not pFrameLocked And cBoolTag(cmdCancel.tag)
         End If
         
   End Select
   
   If mCArray(grdData.Row, GCOL.C_CANCEL_PAY_FLAG) = "Y" Then
      chkPaid.Enabled = False
      cmdPaid.Enabled = False
      mskDate(3).Enabled = False
      cmdDate(3).Enabled = False
      txtSellerReceiptNo.Enabled = False
      mskDate(4).Enabled = False
      cmdDate(4).Enabled = False
      mskDate(7).Enabled = False
      cmdDate(7).Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailSubMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailSubMode", gErrhandler.LastErrMsg
End Sub

Private Function DecodeSellerReceiptType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case SELLER_RECEIPT_TYPE_V
         DecodeSellerReceiptType = 1
      Case SELLER_RECEIPT_TYPE_N
         DecodeSellerReceiptType = 2
      Case Else
         DecodeSellerReceiptType = 2 '0  ' default ไว้ที่ใบเสร็จรับเงิน
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeSellerReceiptType")
   Err.Raise gErrhandler.LastErrNo, "DecodeSellerReceiptType", gErrhandler.LastErrMsg
End Function

Private Function DecodeChequeCancelType(ByVal pIndex As Integer, ByVal pValue As String) As Boolean
On Error GoTo ErrHandle
   
   Select Case pValue
      Case CHEQUE_CANCEL_TYPE_1
         DecodeChequeCancelType = IIf(pIndex = CA_CANCEL_TYPE_1, True, False)
      Case CHEQUE_CANCEL_TYPE_2
         DecodeChequeCancelType = IIf(pIndex = CA_CANCEL_TYPE_2, True, False)
      Case CHEQUE_CANCEL_TYPE_3
         DecodeChequeCancelType = IIf(pIndex = CA_CANCEL_TYPE_3, True, False)
      Case CHEQUE_CANCEL_TYPE_4
         DecodeChequeCancelType = IIf(pIndex = CA_CANCEL_TYPE_4, True, False)
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeChequeCancelType")
   Err.Raise gErrhandler.LastErrNo, "DecodeChequeCancelType", gErrhandler.LastErrMsg
End Function

Private Function DecodeChequeStatus(ByVal pValue As String) As String
On Error GoTo ErrHandle
   
   Select Case pValue
      Case CHEQUE_STATUS_Y
         DecodeChequeStatus = CHEQUE_STATUS_Y_DESC
      Case CHEQUE_STATUS_N
         DecodeChequeStatus = CHEQUE_STATUS_N_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeChequeStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeChequeStatus", gErrhandler.LastErrMsg
End Function

Private Function EncodeStage(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeStage = CHEQUE_STAGE_CREATE
      Case 1
         EncodeStage = CHEQUE_STAGE_SIGNED
      Case 2
         EncodeStage = CHEQUE_STAGE_PAID
      Case 3
         EncodeStage = CHEQUE_STAGE_CASHED
      Case 4
         EncodeStage = CHEQUE_STAGE_GFMIS_PAID
      Case 5
         EncodeStage = CHEQUE_STAGE_ALL
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeStage")
   Err.Raise gErrhandler.LastErrNo, "EncodeStage", gErrhandler.LastErrMsg
End Function

Private Function EncodeChequeStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeChequeStatus = CHEQUE_STATUS_Y
      Case 1
         EncodeChequeStatus = CHEQUE_STATUS_N
      Case 2
         EncodeChequeStatus = CHEQUE_STATUS_A
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeChequeStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeChequeStatus", gErrhandler.LastErrMsg
End Function

Private Function EncodeSellerReceiptType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 1
         EncodeSellerReceiptType = SELLER_RECEIPT_TYPE_V
      Case 2
         EncodeSellerReceiptType = SELLER_RECEIPT_TYPE_N
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeSellerReceiptType")
   Err.Raise gErrhandler.LastErrNo, "EncodeSellerReceiptType", gErrhandler.LastErrMsg
End Function

Private Function EncodeChequeCancelType() As String
On Error GoTo ErrHandle
   
   If optCancelType(CA_CANCEL_TYPE_1).value = True Then
      EncodeChequeCancelType = CHEQUE_CANCEL_TYPE_1
   ElseIf optCancelType(CA_CANCEL_TYPE_2).value = True Then
      EncodeChequeCancelType = CHEQUE_CANCEL_TYPE_2
   ElseIf optCancelType(CA_CANCEL_TYPE_3).value = True Then
      EncodeChequeCancelType = CHEQUE_CANCEL_TYPE_3
   ElseIf optCancelType(CA_CANCEL_TYPE_4).value = True Then
      EncodeChequeCancelType = CHEQUE_CANCEL_TYPE_4
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeChequeCancelType")
   Err.Raise gErrhandler.LastErrNo, "EncodeChequeCancelType", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
     
   If Not AccValidate_Lengh(txtChequeNoFrom.Text, "เลขที่เช็ค (จาก) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNoFrom.Enabled Then
         txtChequeNoFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtChequeNoTo.Text, "เลขที่เช็ค (ถึง) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNoTo.Enabled Then
         txtChequeNoTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_TextBox_FromTo(txtChequeNoFrom, txtChequeNoTo, "เลขที่เช็ค (จาก) ", "เลขที่เช็ค (ถึง) ", False, False, TextBoxStyle_Number, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtChequeNoFrom.Enabled Then
               txtChequeNoFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtChequeNoTo.Enabled Then
               txtChequeNoTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_CHEQUE_DATE_FROM), mskDate(CA_CHEQUE_DATE_TO), "วันที่เช็ค (จาก)", "วันที่เช็ค (ถึง)", False, False, True, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_CHEQUE_DATE_FROM).Enabled Then
               mskDate(CA_CHEQUE_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_CHEQUE_DATE_TO).Enabled Then
               mskDate(CA_CHEQUE_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtChequeAmtFrom, txtChequeAmtTo, "จำนวนเงิน (จาก)", "จำนวนเงิน (ถึง)", False, False, TextBoxStyle_Number) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtChequeAmtFrom.Enabled Then
               txtChequeAmtFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtChequeAmtTo.Enabled Then
               txtChequeAmtTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail(ByVal pOption As Integer) As Boolean
On Error GoTo ErrHandle
   
   Dim blnRequire As Boolean
   
   ValidateDetail = False
   
   Select Case pOption
      Case OPT_SIGNED
         If chkSigned.value = CHK_TRUE Then
            If Not AccValidate_Date(mskDate(CA_SIGNED_DATE).Text, "วันที่ลงนาม", True, True) Then
               mLock.UnlockUI
               If mskDate(CA_SIGNED_DATE).Enabled Then
                  mskDate(CA_SIGNED_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date_Compare(mskDate(CA_SIGNED_DATE).Text, mCArray(grdData.Row, GCOL.C_CHEQUE_DATE), "วันที่ลงนาม", "วันที่เช็ค", DATECMP_LESSER) Then
               mLock.UnlockUI
               If mskDate(CA_SIGNED_DATE).Enabled Then
                  mskDate(CA_SIGNED_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Lengh(cboSignName.Text, "ผู้สั่งจ่าย", 1, 100, True, True) Then
               mLock.UnlockUI
               If cboSignName.Enabled Then cboSignName.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Lengh(cboCoSignName.Text, "ผู้ร่วมสั่งจ่าย", 0, 100, False, True) Then
               mLock.UnlockUI
               If cboSignName.Enabled Then cboSignName.SetFocus
               GoTo BEFORE_EXIT
            End If
            Dim clsV As clsValidateCboOfficer
            Set clsV = New clsValidateCboOfficer
            Call clsV.AddCombo(cboSignName)
            Call clsV.AddCombo(cboCoSignName)
            If Not clsV.Validate Then
               GoTo BEFORE_EXIT
            End If
            
         End If
         
      Case OPT_PAID
         If chkPaid.value = CHECKED Then
            If Not AccValidate_Date(mskDate(CA_PAID_DATE).Text, "วันที่จ่ายเช็ค", True, True) Then
               mLock.UnlockUI
               If mskDate(CA_PAID_DATE).Enabled Then
                  mskDate(CA_PAID_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date_Compare(mskDate(CA_PAID_DATE).Text, mCArray(grdData.Row, GCOL.C_SIGNED_DATE), "วันที่จ่ายเช็ค", "วันที่ลงนาม", DATECMP_LESSER) Then
               mLock.UnlockUI
               If mskDate(CA_PAID_DATE).Enabled Then
                  mskDate(CA_PAID_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            
            If mCArray(grdData.Row, GCOL.C_REQUIRE_FLAG) = "N" Then
               blnRequire = False
            Else
               blnRequire = True
            End If
            
            If cboSellerReceiptType.listindex <= 0 And blnRequire Then
               MsgBox GetMsg(Require_Data_Combo, lblSellerReceiptType), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboSellerReceiptType.Enabled Then
                  cboSellerReceiptType.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Lengh(txtSellerReceiptNo.Text, lblSellerReceiptNo.Caption, 1, 250, blnRequire) Then
               mLock.UnlockUI
               If txtSellerReceiptNo.Enabled Then
                  txtSellerReceiptNo.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date(mskDate(CA_SELLER_RECEIPT_DATE).Text, lblDate(CA_SELLER_RECEIPT_DATE).Caption, blnRequire, True) Then
               mLock.UnlockUI
               If mskDate(CA_SELLER_RECEIPT_DATE).Enabled Then
                  mskDate(CA_SELLER_RECEIPT_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date(mskDate(CA_SELLER_RECEIPT_DATE_TO).Text, "วันที่ใบเสร็จ (ถึง)", False, True) Then
               mLock.UnlockUI
               If mskDate(CA_SELLER_RECEIPT_DATE_TO).Enabled Then
                  mskDate(CA_SELLER_RECEIPT_DATE_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If mskDate(CA_SELLER_RECEIPT_DATE_TO).Text <> gConstMskDate Then
               If Not AccValidate_Date_FromTo(mskDate(CA_SELLER_RECEIPT_DATE).Text, mskDate(CA_SELLER_RECEIPT_DATE_TO).Text, lblDate(CA_SELLER_RECEIPT_DATE).Caption, "วันที่ใบเสร็จ (ถึง)", blnRequire, False) Then
                  mLock.UnlockUI
                  If mskDate(CA_SELLER_RECEIPT_DATE).Enabled Then
                     mskDate(CA_SELLER_RECEIPT_DATE).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
            End If
            
         End If
         
      Case OPT_CASHED
         If chkCashed.value = CHK_TRUE Then
            If Not AccValidate_Date(mskDate(CA_CASHED_DATE).Text, chkCashed.Caption, True, True) Then
               mLock.UnlockUI
               If mskDate(CA_CASHED_DATE).Enabled Then
                  mskDate(CA_CASHED_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date_Compare(mskDate(CA_CASHED_DATE).Text, mCArray(grdData.Row, GCOL.C_PAY_DATE), chkCashed.Caption, "วันที่จ่ายเช็ค", DATECMP_LESSER) Then
               mLock.UnlockUI
               If mskDate(CA_PAID_DATE).Enabled Then
                  mskDate(CA_PAID_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
      Case OPT_GFMIS_PAY
         If chkSAPR3.value = CHK_TRUE Then
            If Not AccValidate_Lengh(txtSAPR3.Text, chkSAPR3.Caption, 10, 10, True) Then
               mLock.UnlockUI
               If txtSAPR3.Enabled Then
                  txtSAPR3.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not AccValidate_Date(mskDate(CA_SAPR3_DATE).Text, "วันที่บันทึกจ่ายเงินในระบบ GFMIS", True, True) Then
               mLock.UnlockUI
               If mskDate(CA_SAPR3_DATE).Enabled Then
                  mskDate(CA_SAPR3_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Date_Compare(mskDate(CA_SAPR3_DATE).Text, mCArray(grdData.Row, GCOL.C_PAY_DATE), "วันที่บันทึกจ่ายเงินในระบบ GFMIS", "วันที่จ่ายเงิน", DATECMP_LESSER) Then
               mLock.UnlockUI
               If mskDate(CA_SAPR3_DATE).Enabled Then
                  mskDate(CA_SAPR3_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
      Case OPT_CANCEL
         If optCancelType(CA_CANCEL_TYPE_1).value = False _
         And optCancelType(CA_CANCEL_TYPE_2).value = False _
         And optCancelType(CA_CANCEL_TYPE_3).value = False _
         And optCancelType(CA_CANCEL_TYPE_4).value = False Then
            MsgBox GetMsg(Reguire_OptionButton, lblCancelType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If optCancelType(CA_CANCEL_TYPE_1).Enabled Then
               optCancelType(CA_CANCEL_TYPE_1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
            If Not AccValidate_Date(mskDate(CA_CANCEL_DATE).Text, "วันที่ยกเลิก", True, True) Then
               mLock.UnlockUI
               If mskDate(CA_CANCEL_DATE).Enabled Then
                  mskDate(CA_CANCEL_DATE).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
          If mCArray(grdData.Row, GCOL.C_PAY_DATE) <> "" Then
                If Not AccValidate_Date_Compare(mskDate(CA_CANCEL_DATE).Text, mCArray(grdData.Row, GCOL.C_PAY_DATE), "วันที่ยกเลิก", "วันที่จ่ายเงิน", DATECMP_LESSER) Then
                   mLock.UnlockUI
                   If mskDate(CA_CANCEL_DATE).Enabled Then
                      mskDate(CA_CANCEL_DATE).SetFocus
                   End If
                   GoTo BEFORE_EXIT
                End If
         End If
         
         If Len(Trim$(txtCancelRemark.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, lblCancelRemark.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtCancelRemark.Enabled Then
               txtCancelRemark.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         
   End Select
   
   ValidateDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ListCheque(Optional ByVal pShowDataNotFound As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strOrgID As String
   Dim strBookBankID As String
   Dim strChequeDateFrom As String
   Dim strChequeDateTo As String
   Dim strChequeNoFrom As String
   Dim strChequeNoTo As String
   Dim strChequeAmtFrom As String
   Dim strChequeAmtTo As String
   Dim strStage As String
   Dim strStatus As String
   Dim strOrderBy As String
   
   ListCheque = False
   
   strServiceName = "A3_LstCheque"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strBookBankID = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
   strChequeDateFrom = DateDMY2YMD(mskDate(CA_CHEQUE_DATE_FROM).Text)
   strChequeDateTo = DateDMY2YMD(mskDate(CA_CHEQUE_DATE_TO).Text)
   strChequeNoFrom = txtChequeNoFrom.Text
   strChequeNoTo = txtChequeNoTo.Text
   strChequeAmtFrom = IIf(Len(txtChequeAmtFrom.Text) = 0, "", Format_Number(txtChequeAmtFrom.Text, 2, False))
   strChequeAmtTo = IIf(Len(txtChequeAmtTo.Text) = 0, "", Format_Number(txtChequeAmtTo.Text, 2, False))
   strStage = EncodeStage(cboStage.listindex)
   strStatus = EncodeChequeStatus(cboStatus.listindex)
   strOrderBy = CHEQUE_ORDER_BY_2
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BOOK_BANK_ID", strBookBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CQ_DATE", strChequeDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_CQ_DATE", strChequeDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CQ_NO", strChequeNoFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_CQ_NO", strChequeNoTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CHEQUE_AMT", strChequeAmtFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_CHEQUE_AMT", strChequeAmtTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", strStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", strStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORDER_BY", strOrderBy) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, pShowDataNotFound) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_CHEQUE_ID, "CHEQUE_ID")
      Call .SetValue(GCOL.C_CHEQUE_NO, "CHEQUE_NO")
      Call .SetValue(GCOL.C_CHEQUE_DATE, "CHEQUE_DATE")
      Call .SetValue(GCOL.C_REQ_NO, "REQ_NO")
      Call .SetValue(GCOL.C_PAYEE, "PAYEE")
      Call .SetValue(GCOL.C_CHEQUE_AMT, "CHEQUE_AMT")
      Call .SetValue(GCOL.C_SIGNED_DATE, "SIGN_DATE")
      Call .SetValue(GCOL.C_PAY_DATE, "PAY_DATE")
      Call .SetValue(GCOL.C_SELLER_RECEIPT_NO, "SELLER_RECEIPT_NO")
      Call .SetValue(GCOL.C_SELLER_RECEIPT_TYPE, "SELLER_RECEIPT_TYPE")
      Call .SetValue(GCOL.C_SELLER_RECEIPT_DATE, "SELLER_RECEIPT_DATE")
      Call .SetValue(GCOL.C_CASHED_DATE, "CASHED_DATE")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
      Call .SetValue(GCOL.C_RECEIVE_ID, "RECEIVE_ID")
      Call .SetValue(GCOL.C_CANCEL_TYPE, "CANCEL_TYPE")
      Call .SetValue(GCOL.C_CANCEL_REMARK, "CANCEL_REMARK")
      Call .SetValue(GCOL.C_REQ_REF, "REQ_REF")
      Call .SetValue(GCOL.C_SAP_R3_NO, "SAP_R3_NO")
      Call .SetValue(GCOL.C_GFMIS_PAY_DATE, "GFMIS_PAY_DATE")
      Call .SetValue(GCOL.C_CREATE_NAME, "CREATE_NAME")
      Call .SetValue(GCOL.C_REF_REQ_FLAG, "REF_REQ_FLAG")
      Call .SetValue(GCOL.C_REF_CHEQUE_FLAG, "REF_CHEQUE_FLAG")
      Call .SetValue(GCOL.C_BORROW_FLAG, "BORROW_FLAG")
      Call .SetValue(GCOL.C_SIGN_NAME, "SIGN_NAME")
      Call .SetValue(GCOL.C_CO_SIGN_NAME, "CO_SIGN_NAME")
      Call .SetValue(GCOL.C_SELLER_RECEIPT_DATE_TO, "SELLER_RECEIPT_DATE_TO")
      Call .SetValue(GCOL.C_REQUIRE_FLAG, "REQUIRE_FLAG")
      Call .SetValue(GCOL.C_CANCEL_PAY_FLAG, "CANCEL_PAY_FLAG")
      Call .SetValue(GCOL.C_CANCEL_DATE, "CANCEL_DATE")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_CHEQUE_ID) = .GetValue(GCOL.C_CHEQUE_ID)
         strData(GCOL.C_CHEQUE_NO) = .GetValue(GCOL.C_CHEQUE_NO)
         strData(GCOL.C_CHEQUE_DATE) = ThaiDate(.GetValue(GCOL.C_CHEQUE_DATE))
         strData(GCOL.C_REQ_NO) = .GetValue(GCOL.C_REQ_NO)
         strData(GCOL.C_PAYEE) = .GetValue(GCOL.C_PAYEE)
         strData(GCOL.C_CHEQUE_AMT) = Format_Number(.GetValue(GCOL.C_CHEQUE_AMT))
         strData(GCOL.C_SIGNED_DATE) = ThaiDate(.GetValue(GCOL.C_SIGNED_DATE))
         strData(GCOL.C_PAY_DATE) = ThaiDate(.GetValue(GCOL.C_PAY_DATE))
         strData(GCOL.C_SELLER_RECEIPT_NO) = .GetValue(GCOL.C_SELLER_RECEIPT_NO)
         strData(GCOL.C_SELLER_RECEIPT_TYPE) = .GetValue(GCOL.C_SELLER_RECEIPT_TYPE)
         strData(GCOL.C_SELLER_RECEIPT_DATE) = ThaiDate(.GetValue(GCOL.C_SELLER_RECEIPT_DATE))
         strData(GCOL.C_CASHED_DATE) = ThaiDate(.GetValue(GCOL.C_CASHED_DATE))
         strData(GCOL.C_STATUS) = .GetValue(GCOL.C_STATUS)
         strData(GCOL.C_STATUS_DESC) = DecodeChequeStatus(strData(GCOL.C_STATUS))
         strData(GCOL.C_RECEIVE_ID) = .GetValue(GCOL.C_RECEIVE_ID)
         strData(GCOL.C_CANCEL_TYPE) = .GetValue(GCOL.C_CANCEL_TYPE)
         strData(GCOL.C_CANCEL_REMARK) = .GetValue(GCOL.C_CANCEL_REMARK)
         strData(GCOL.C_REQ_REF) = .GetValue(GCOL.C_REQ_REF)
         strData(GCOL.C_CREATE_NAME) = .GetValue(GCOL.C_CREATE_NAME)
         strData(GCOL.C_SAP_R3_NO) = .GetValue(GCOL.C_SAP_R3_NO)
         strData(GCOL.C_GFMIS_PAY_DATE) = ThaiDate(.GetValue(GCOL.C_GFMIS_PAY_DATE))
         strData(GCOL.C_REF_REQ_FLAG) = .GetValue(GCOL.C_REF_REQ_FLAG)
         strData(GCOL.C_REF_CHEQUE_FLAG) = .GetValue(GCOL.C_REF_CHEQUE_FLAG)
         strData(GCOL.C_BORROW_FLAG) = .GetValue(GCOL.C_BORROW_FLAG)
         strData(GCOL.C_SIGN_NAME) = .GetValue(GCOL.C_SIGN_NAME)
         strData(GCOL.C_CO_SIGN_NAME) = .GetValue(GCOL.C_CO_SIGN_NAME)
         strData(GCOL.C_SELLER_RECEIPT_DATE_TO) = ThaiDate(.GetValue(GCOL.C_SELLER_RECEIPT_DATE_TO))
         strData(GCOL.C_REQUIRE_FLAG) = .GetValue(GCOL.C_REQUIRE_FLAG)
         strData(GCOL.C_CANCEL_PAY_FLAG) = .GetValue(GCOL.C_CANCEL_PAY_FLAG)
         strData(GCOL.C_CANCEL_DATE) = ThaiDate(.GetValue(GCOL.C_CANCEL_DATE))
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListCheque = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListCheque")
   Err.Raise gErrhandler.LastErrNo, "ListCheque", gErrhandler.LastErrMsg
End Function

Private Function UpdateChequeStatus(ByVal pOption As Integer) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strChequeID As String
   Dim strServiceOption As String
   Dim strSignFlag As String
   Dim strSignDate As String
   Dim strSignName As String
   Dim strCoSignName As String
   Dim strPayFlag As String
   Dim strBorrowFlag As String
   Dim strPayDate As String
   Dim strReqRef As String
   Dim strRefReqFlag As String
   Dim strSellerReceiptNo As String
   Dim strSellerReceiptType As String
   Dim strSellerReceiptDate As String
   Dim strSellerReceiptDateTo As String
   Dim strCashedFlag As String
   Dim strCashedDate As String
   Dim strCancelType As String
   Dim strCancelRemark As String
   Dim strUserFullname As String
   Dim strBudgetYear As String
   Dim strSAPR3No As String
   Dim strGFMISPayDate As String
   Dim strCancelDate As String
   
   UpdateChequeStatus = False
   
   strServiceName = "A3_UpdChequeStatus"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strChequeID = mCArray(grdData.Row, GCOL.C_CHEQUE_ID)
   strRefReqFlag = mCArray(grdData.Row, GCOL.C_REF_REQ_FLAG)
   
   Select Case pOption
      Case OPT_SIGNED
         strServiceOption = SVO_SIGNED
         strSignFlag = IIf(chkSigned.value = CHK_TRUE, FLAG_Y, FLAG_N)
         strSignDate = DateDMY2YMD(mskDate(CA_SIGNED_DATE).Text)
         strSignName = Trim$(cboSignName.Text)
         strCoSignName = Trim$(cboCoSignName.Text)
         
      Case OPT_PAID
         strServiceOption = SVO_PAID
         strBorrowFlag = mCArray(grdData.Row, GCOL.C_BORROW_FLAG)
         strPayFlag = IIf(chkPaid.value = CHK_TRUE, FLAG_Y, FLAG_N)
         strPayDate = DateDMY2YMD(mskDate(CA_PAID_DATE).Text)
         strReqRef = mCArray(grdData.Row, GCOL.C_REQ_REF)
         strSellerReceiptNo = Trim$(txtSellerReceiptNo.Text)
         strSellerReceiptType = EncodeSellerReceiptType(cboSellerReceiptType.listindex)
         strSellerReceiptDate = DateDMY2YMD(mskDate(CA_SELLER_RECEIPT_DATE).Text)
         strSellerReceiptDateTo = DateDMY2YMD(mskDate(CA_SELLER_RECEIPT_DATE_TO).Text)
         
         If strPayFlag = FLAG_Y Then
            strBudgetYear = GetBudgetYear(mskDate(CA_PAID_DATE).Text)
            
'            If mCArray(grdData.row, GCOL.C_REQ_REF) <> "3" Then
               If Not mClsJournal.AddVar_InsAcc(lngSin) Then
                  GoTo BEFORE_EXIT
               End If
'            End If
         End If
         
      Case OPT_CASHED
         strServiceOption = SVO_CASHED
         strCashedFlag = IIf(chkCashed.value = CHK_TRUE, FLAG_Y, FLAG_N)
         strCashedDate = DateDMY2YMD(mskDate(CA_CASHED_DATE).Text)
      
      Case OPT_GFMIS_PAY
         strServiceOption = SVO_GFMIS_PAY
         strPayFlag = IIf(chkSAPR3.value = CHK_TRUE, FLAG_Y, FLAG_N)
         strSAPR3No = txtSAPR3.Text
         strGFMISPayDate = DateDMY2YMD(mskDate(CA_SAPR3_DATE).Text)
         
      Case OPT_CANCEL
         strServiceOption = SVO_CANCEL
         strCancelType = EncodeChequeCancelType
         strCancelRemark = Trim$(txtCancelRemark.Text)
         strCancelDate = DateDMY2YMD(mskDate(CA_CANCEL_DATE).Text)
         
         If Len(mCArray(grdData.Row, GCOL.C_PAY_DATE)) <> 0 Then
            strPayDate = DateDMY2YMD(mCArray(grdData.Row, GCOL.C_PAY_DATE))
            
'            If mCArray(grdData.row, GCOL.C_REQ_REF) <> "3" Then
               If Not mClsJournal.AddVar_InsAcc(lngSin) Then
                  GoTo BEFORE_EXIT
               End If
'            End If
         End If
         
   End Select
   
   strUserFullname = ""
   
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_ID", strChequeID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SIGN_FLAG", strSignFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SIGN_DATE", strSignDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SIGN_NAME", strSignName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CO_SIGN_NAME", strCoSignName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_FLAG", strPayFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_FLAG", strBorrowFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_DATE", strPayDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQ_REF", strReqRef) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REF_REQ_FLAG", strRefReqFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_RECEIPT_NO", strSellerReceiptNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_RECEIPT_TYPE", strSellerReceiptType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_RECEIPT_DATE", strSellerReceiptDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_RECEIPT_DATE_TO", strSellerReceiptDateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USER_FULLNAME", strUserFullname) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CASHED_FLAG", strCashedFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CASHED_DATE", strCashedDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CANCEL_TYPE", strCancelType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CANCEL_REMARK", strCancelRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_PAY_DATE", strGFMISPayDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SAP_R3_NO", strSAPR3No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CANCEL_DATE", strCancelDate) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateChequeStatus = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateChequeStatus")
   Err.Raise gErrhandler.LastErrNo, "UpdateChequeStatus", gErrhandler.LastErrMsg
End Function

Private Function ListChequeForJournal(Optional ByVal pInvertFlag As Boolean = False) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strChequeID As String
   Dim strPayDate As String
   Dim strInvertFlag As String
   Dim strReceiveID As String
   
   ListChequeForJournal = False
   
   strServiceName = "A3_LstChequeForJournal"
   
   Set mCArrayJournal = New CgrdArray
   mCArrayJournal.Init (GCOL_JR.C_JR_COUNT)
   mCArrayJournal.Clear

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strChequeID = mCArray(grdData.Row, GCOL.C_CHEQUE_ID)
    If pInvertFlag Then
       strPayDate = DateDMY2YMD(mskDate(CA_CANCEL_DATE).Text)
    Else
       strPayDate = DateDMY2YMD(mskDate(CA_PAID_DATE).Text)
    End If
   
   strInvertFlag = IIf(pInvertFlag = True, "Y", "")
   strReceiveID = mCArray(grdData.Row, GCOL.C_RECEIVE_ID)
      
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_ID", strChequeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PAY_DATE", strPayDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INVERT_FLAG", strInvertFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_ID", strReceiveID) Then GoTo BEFORE_EXIT
    
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL_JR.C_JR_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL_JR.C_JR_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL_JR.C_JR_JOURNAL_DESC, "JOURNAL_DESC")
      Call .SetValue(GCOL_JR.C_JR_EF_TYPE, "EF_TYPE")
      Call .SetValue(GCOL_JR.C_JR_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL_JR.C_JR_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL_JR.C_JR_JR_FLAG, "JR_FLAG")
      Call .SetValue(GCOL_JR.C_JR_JR_AMT, "JR_AMT")
      
      For i = 1 To lngRowCount
         strData(GCOL_JR.C_JR_JOURNAL_DESC) = .GetValue(GCOL_JR.C_JR_JOURNAL_DESC)
         strData(GCOL_JR.C_JR_EF_TYPE) = .GetValue(GCOL_JR.C_JR_EF_TYPE)
         strData(GCOL_JR.C_JR_BUDGET_YEAR) = .GetValue(GCOL_JR.C_JR_BUDGET_YEAR)
         strData(GCOL_JR.C_JR_ACC_ID) = .GetValue(GCOL_JR.C_JR_ACC_ID)
         strData(GCOL_JR.C_JR_JR_FLAG) = .GetValue(GCOL_JR.C_JR_JR_FLAG)
         strData(GCOL_JR.C_JR_JR_AMT) = .GetValue(GCOL_JR.C_JR_JR_AMT)
         
         If Not mCArrayJournal.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   ListChequeForJournal = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListChequeForJournal")
   Err.Raise gErrhandler.LastErrNo, "ListChequeForJournal", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal(Optional ByVal pInvertFlag As Boolean = False) As Boolean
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
   Dim strAccID As String
   Dim strTmpEfType As String
   Dim strTmpJournalDesc  As String
   
   If Not ListChequeForJournal(pInvertFlag) Then
      GoTo BEFORE_EXIT
   End If
   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
   For i = 1 To mCArrayJournal.ItemCount
      strBudgetYear = mCArrayJournal(i, GCOL_JR.C_JR_BUDGET_YEAR)
      strOrgID = mskOrgCode.tag
      
      If pInvertFlag Then
            strJournalDate = DateDMY2YMD(mskDate(CA_CANCEL_DATE).Text)
      Else
            strJournalDate = DateDMY2YMD(mskDate(CA_PAID_DATE).Text)
      End If
      
      strJournalDesc = mCArrayJournal(i, GCOL_JR.C_JR_JOURNAL_DESC)
      strEfType = mCArrayJournal(i, GCOL_JR.C_JR_EF_TYPE)
      strJrFlag = mCArrayJournal(i, GCOL_JR.C_JR_JR_FLAG)
      strJrAmt = mCArrayJournal(i, GCOL_JR.C_JR_JR_AMT)
      strAccID = mCArrayJournal(i, GCOL_JR.C_JR_ACC_ID)
      
      If (strEfType <> strTmpEfType Or strJournalDesc <> strTmpJournalDesc) Then
         Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
      End If
      
      Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, strAccID, "", "", "")
      strTmpEfType = strEfType
      strTmpJournalDesc = strJournalDesc
   Next i
   
   If Not mClsJournal.ShowLookUpAccJR Then
      GoTo BEFORE_EXIT
   End If
   
   LookUpAccJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function
