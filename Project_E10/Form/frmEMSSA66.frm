VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA66 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7320
   ClientLeft      =   120
   ClientTop       =   2130
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7320
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEditPrice 
      Caption         =   "แก้ไขราคา"
      Height          =   375
      Left            =   5040
      TabIndex        =   37
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1260
      TabIndex        =   7
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2520
      TabIndex        =   8
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9195
      TabIndex        =   10
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3765
      TabIndex        =   9
      Top             =   6690
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การเบิกของข้ามศูนย์เครื่องจักรกล (พ. 20)"
      Height          =   6645
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1700
         Left            =   0
         TabIndex        =   18
         Top             =   -90
         Width           =   11595
         Begin VB.CommandButton cmdF101 
            Caption         =   "..."
            Height          =   315
            Left            =   8340
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   530
            Width           =   345
         End
         Begin EMS.SmartTextBox txtF101No 
            Height          =   315
            Left            =   6075
            TabIndex        =   45
            Top             =   530
            Width           =   2235
            _ExtentX        =   3942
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
         Begin VB.CommandButton cmdTender 
            Caption         =   "..."
            Height          =   315
            Left            =   3865
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   180
            Width           =   345
         End
         Begin VB.CommandButton cmdTenderDate 
            Height          =   315
            Left            =   2740
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   530
            Width           =   375
         End
         Begin EMS.SmartTextBox txtTenderNo 
            Height          =   315
            Left            =   1600
            TabIndex        =   0
            Top             =   180
            Width           =   2235
            _ExtentX        =   3942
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
         Begin EMS.SmartTextBox txtTenderPlace 
            Height          =   315
            Left            =   1605
            TabIndex        =   2
            Top             =   875
            Width           =   6710
            _ExtentX        =   11827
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
         Begin MSMask.MaskEdBox mskTenderDate 
            Height          =   315
            Left            =   1600
            TabIndex        =   1
            Top             =   530
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1605
            TabIndex        =   31
            Top             =   1215
            Width           =   6710
            _ExtentX        =   11827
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
         Begin EMS.SmartTextBox txtTenderName 
            Height          =   315
            Left            =   6075
            TabIndex        =   3
            Top             =   180
            Width           =   5320
            _ExtentX        =   9393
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
         Begin MSMask.MaskEdBox mskTenderTime 
            Height          =   315
            Left            =   3650
            TabIndex        =   52
            Top             =   530
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Enabled         =   0   'False
            MaxLength       =   5
            Mask            =   "##.##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF101Date 
            Height          =   315
            Left            =   9390
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   525
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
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
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ - "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   8540
            TabIndex        =   58
            Top             =   1275
            Width           =   600
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   8805
            TabIndex        =   57
            Top             =   585
            Width           =   480
         End
         Begin VB.Label lblF101 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิง พ.1-01 เลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4640
            TabIndex        =   44
            Top             =   590
            Width           =   1305
         End
         Begin VB.Label lblTenderPlace 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานที่ประกวดราคา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   43
            Top             =   935
            Width           =   1410
         End
         Begin VB.Label lblTenderName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อโครงการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5145
            TabIndex        =   33
            Top             =   240
            Width           =   810
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   700
            TabIndex        =   32
            Top             =   1275
            Width           =   810
         End
         Begin VB.Label lblTenderNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่โครงการ"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   525
            TabIndex        =   21
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เมื่อวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   935
            TabIndex        =   20
            Top             =   590
            Width           =   585
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เวลา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3225
            TabIndex        =   19
            Top             =   590
            Width           =   330
         End
      End
      Begin EMS.SmartTextBox txtUpdateDatetime 
         Height          =   315
         Left            =   9795
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Locked          =   -1  'True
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
         Left            =   6435
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Locked          =   -1  'True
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
         Left            =   3705
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Locked          =   -1  'True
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
         Left            =   570
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Locked          =   -1  'True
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เสนอประกวดราคา"
         Height          =   4560
         Left            =   0
         TabIndex        =   16
         Top             =   1660
         Width           =   11595
         Begin EMS.ComboSelect cboVat 
            Height          =   315
            Left            =   1875
            TabIndex        =   53
            Top             =   3880
            Width           =   2805
            _ExtentX        =   4948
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
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการประกวดราคา"
            Height          =   435
            Left            =   9030
            TabIndex        =   51
            Top             =   3990
            Width           =   2295
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   10095
            TabIndex        =   42
            Top             =   3570
            Width           =   1215
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   10100
            TabIndex        =   41
            Top             =   2790
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtSupplierAddr 
            Height          =   315
            Left            =   1875
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   3160
            Width           =   7950
            _ExtentX        =   14023
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin VB.CommandButton cmdSupplier 
            Caption         =   "..."
            Height          =   315
            Left            =   2738
            TabIndex        =   38
            Top             =   2805
            Width           =   360
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   10095
            TabIndex        =   5
            Top             =   3180
            Width           =   1215
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2385
            Left            =   135
            TabIndex        =   4
            Top             =   280
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   4207
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            TabKeyBehavior  =   1
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            BorderStyle     =   2
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSA66.frx":0000
            FormatStyle(2)  =   "frmEMSSA66.frx":015C
            FormatStyle(3)  =   "frmEMSSA66.frx":020C
            FormatStyle(4)  =   "frmEMSSA66.frx":02C0
            FormatStyle(5)  =   "frmEMSSA66.frx":0398
            FormatStyle(6)  =   "frmEMSSA66.frx":0450
            FormatStyle(7)  =   "frmEMSSA66.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA66.frx":0550
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   30
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtSupplierName 
            Height          =   315
            Left            =   3120
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2805
            Width           =   6705
            _ExtentX        =   11827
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
         Begin EMS.SmartTextBox txtSupplierCode 
            Height          =   315
            Left            =   1875
            TabIndex        =   35
            Top             =   2805
            Width           =   840
            _ExtentX        =   1482
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   9999999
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
         Begin EMS.SmartTextBox txtSupplierTaxID 
            Height          =   315
            Left            =   1875
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   3520
            Width           =   2800
            _ExtentX        =   4948
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtVat 
            Height          =   315
            Left            =   4725
            TabIndex        =   50
            Top             =   3880
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Enabled         =   0   'False
            Height          =   375
            Left            =   10100
            TabIndex        =   55
            Top             =   3570
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.CommandButton cmdConfirmDetail 
            Caption         =   "บันทึกรายการ"
            Enabled         =   0   'False
            Height          =   375
            Left            =   10100
            TabIndex        =   54
            Top             =   3180
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            Height          =   195
            Left            =   5160
            TabIndex        =   49
            Top             =   3940
            Width           =   120
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทภาษี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   48
            Top             =   3940
            Width           =   855
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            Height          =   195
            Left            =   1500
            TabIndex        =   39
            Top             =   3220
            Width           =   300
         End
         Begin VB.Label lblSupplierCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสผู้เสนอราคาประกวด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   36
            Top             =   2865
            Width           =   1680
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขประจำตัวผู้เสียภาษี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   17
            Top             =   3580
            Width           =   1560
         End
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5715
         TabIndex        =   29
         Top             =   6345
         Width           =   675
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8790
         TabIndex        =   28
         Top             =   6345
         Width           =   945
      End
      Begin VB.Label Label27 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2970
         TabIndex        =   27
         Top             =   6345
         Width           =   675
      End
      Begin VB.Label Label28 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   60
         TabIndex        =   26
         Top             =   6345
         Width           =   465
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10470
      TabIndex        =   14
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10470
      TabIndex        =   11
      Top             =   6690
      Width           =   1215
   End
End
Attribute VB_Name = "frmEMSSA66"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSA66"
Private Const FORM_TITLE = "บันทึกผลการประกวดราคาด้วยวิธีการทางอิเล็คทรอนิกส์"
Private Const SCREEN_ID = "EMSSA66"
Private mSCREEN_NO As String

Private Const LABEL_DOC_STATUS As String = "สถานะ - "

'Private tender_service As clsTender_DAO
'Private tender_data As clsTender_DTO
'Private tender_data_d As clsTender_DTO

Private WithEvents frmDetail As frmEMSSA67
Attribute frmDetail.VB_VarHelpID = -1

Private FormMode As Enum_ScrMode
Private FormDetailMode As Enum_ScrMode

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mlstWarnFlag As Boolean
Private mWarnDocNO As String

Private last_tender_no As String
Private TENDER_NO As String

Private Enum GRID_DATA
   COL_SUPPLIER_ORDER_NO = 0
   COL_SUPPLIER_TAX_ID
   COL_SUPPLIER_NAME
   COL_OFFER_AMT
   COL_VAT_TYPE_GRID
   COL_VAT_AMT
   COL_FLAG_SELECT
   COL_TENDER_R_ID
   COL_SUPPLIER_ID
   COL_SUPPLIER_CODE
   COL_SUPPLIER_ADDR
   COL_VAT_TYPE
   COL_VAT_RATE
   COL_FLAG_ARREAR
   COL_OFFER_AMT_NOVAT
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   F101
   SUPPLIER
   VAT
   Grid
End Enum

Public Property Get GET_TENDER_NO() As String
   GET_TENDER_NO = TENDER_NO
End Property

Public Property Let SET_TENDER_NO(ByVal val As String)
   TENDER_NO = val
End Property

Public Property Let LstWarnFlag(val As Boolean)
   mlstWarnFlag = val
End Property

Public Property Let WarnDocNO(val As String)
   mWarnDocNO = val
End Property

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   mSCREEN_NO = SCREEN_ID 'Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Call SetServiceCode
   
   Call InitForm_Style(Me, True, True, True)
   
'   Set tender_service = New clsTender_DAO
'   Set tender_data = New clsTender_DTO
'   Set tender_data_d = New clsTender_DTO
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Call InitGrid
   Call LoadControl
   Call SetDocStatus
   
   FormDetailMode = Initial
   Call SetFormDetailMode(FormDetailMode)
   
   FormMode = Initial
   Call SetFormMode(FormMode)
   
   If mlstWarnFlag Then
      FormDetailMode = Ready
      FormMode = Add
      Call SetFormMode(FormMode)
      Call SetFormDetailMode(FormDetailMode)
      If Not GetF101(mWarnDocNO) Then GoTo BEFORE_EXIT
      Call SETUI(F101)
   End If
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "From_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขประจำตัวผู้เสียภาษีอากร", 20, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ประกวดราคา", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เสนอ", 14, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทภาษี", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินภาษี", 16, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "ผู้ชนะการประกวดราคา", 17, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 110

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceCode()
On Error GoTo ErrHandle

'   cmdAdd.tag = SERVICE_CODE_ADD
'   cmdEdit.tag = SERVICE_CODE_EDIT
'   cmdDelete.tag = SERVICE_CODE_DELETE
'   cmdSearch.tag = SERVICE_CODE_SEARCH
'   cmdDetail.tag = "DETAIL"
'   cmdEditPrice.tag = "EDIT_DETAIL"
   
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
   cmdDetail.Enabled = IIf(cmdDetail.Enabled, cBoolTag(cmdDetail.tag), False)
   cmdEditPrice.Enabled = IIf(cmdEditPrice.Enabled, cBoolTag(cmdEditPrice.tag), False)
   
   cmdTender.Enabled = IIf(cmdTender.Enabled, cBoolTag(cmdTender.tag), False)
   
   If Not mLock Is Nothing Then mLock.lockUI
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim tabIndex As Integer
   
   txtTenderNo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdTender.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtTenderName.tabIndex = tabIndex: tabIndex = tabIndex + 1
   mskTenderDate.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdTenderDate.tabIndex = tabIndex: tabIndex = tabIndex + 1
   mskTenderTime.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtF101No.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdF101.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtTenderPlace.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtRemark.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtSupplierCode.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSupplier.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtSupplierTaxID.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cboVat.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtVat.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdAddDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdEditDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDeleteDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdConfirmDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdCancelDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdAdd.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdEdit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDelete.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSearch.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdEditPrice.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdSave.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdCancel.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1

   txtTenderNo.TabStop = True
   cmdTender.TabStop = True
   txtTenderName.TabStop = True
   mskTenderDate.TabStop = True
   cmdTenderDate.TabStop = True
   mskTenderTime.TabStop = True
   txtF101No.TabStop = True
   cmdF101.TabStop = True
   txtTenderPlace.TabStop = True
   txtRemark.TabStop = True

   grdData.TabStop = True
   
   txtSupplierCode.TabStop = True
   cmdSupplier.TabStop = True
   txtSupplierTaxID.TabStop = True
   cboVat.TabStop = True
   txtVat.TabStop = True
   
   cmdAddDetail.TabStop = True
   cmdEditDetail.TabStop = True
   cmdDeleteDetail.TabStop = True
   cmdConfirmDetail.TabStop = True
   cmdCancelDetail.TabStop = True
   
   cmdDetail.TabStop = True
   
   cmdAdd.TabStop = True
   cmdEdit.TabStop = True
   cmdDelete.TabStop = True
   cmdSearch.TabStop = True
   cmdEditPrice.TabStop = True
   
   cmdSave.TabStop = True
   cmdCancel.TabStop = True
   cmdExit.TabStop = True

   txtTenderNo.MaxLength = 50
   txtTenderName.MaxLength = 250
   txtTenderPlace.MaxLength = 250

   txtF101No.MaxLength = 20
   txtRemark.MaxLength = 250

   txtSupplierCode.MaxLength = 4
   txtVat.MaxLength = 2

   cmdTenderDate.Picture = LoadResPicture("CALENDAR", 0)
   mskTenderDate = gConstMskDate
   mskTenderTime = gConstMskTime

   Call cboVat.AddItemData(gVatType.IncVatName, , gVatType.IncVat)
   Call cboVat.AddItemData(gVatType.ExcVatName, , gVatType.ExcVat)
   Call cboVat.AddItemData(gVatType.NoVatName, , gVatType.NoVat)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetDocStatus()
On Error GoTo ErrHandle
   
   Dim blnDocStatusOK As Boolean
   Dim blnNoStatus As Boolean
   Dim blnReady As Boolean
    
'   If tender_data.GET_DOC_STATUS = "" Then
'      blnNoStatus = True
'   ElseIf tender_data.GET_DOC_STATUS = FLAG_Y Then
'      blnDocStatusOK = True
'   End If
   
   If FormMode = Ready Then blnReady = True
   
   cmdEdit.Enabled = Not blnDocStatusOK And blnReady
   cmdDelete.Enabled = Not blnDocStatusOK And blnReady
   
'   lblStatus.Caption = IIf(Not blnNoStatus, LABEL_DOC_STATUS & tender_data.GET_DOC_STATUS_DESC, "")
   lblStatus.Caption = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailByStatus()
On Error GoTo ErrHandle

   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim blnIsNew As Boolean
   Dim blnArrear As Boolean
   Dim blnQualify As Boolean
   Dim blnHaveData As Boolean
   
   If mCArray.data(grdData.row, GRID_DATA.COL_TENDER_R_ID) = "" Then
      blnIsNew = True
   End If
   
   If mCArray.data(grdData.row, GRID_DATA.COL_FLAG_ARREAR) = "Y" Then
      blnArrear = True
   End If

   If val(mCArray.data(grdData.row, GRID_DATA.COL_OFFER_AMT)) > 0 Then
      blnHaveData = True
   End If
   
'   If tender_data.GET_FLAG_QUALIFY = FLAG_Y Then
'      blnQualify = True
'   End If
   
   txtSupplierCode.Locked = Not blnArrear Or blnHaveData
   cmdSupplier.Enabled = blnArrear And Not blnHaveData
   cboVat.Enabled = blnArrear And Not blnHaveData
   txtVat.Locked = (Not blnArrear Or blnHaveData) Or IIf(cboVat.ValueStr = gVatType.NoVat, True, False)
   
   cmdEditDetail.Enabled = blnArrear And Not blnHaveData
   cmdDeleteDetail.Enabled = blnArrear And Not blnHaveData
   
   cmdDetail.Enabled = Not blnIsNew And cBoolTag(cmdDetail.tag)
   
   cmdAddDetail.Enabled = Not blnQualify
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailByStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDetailByStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetFlagQualify()
On Error GoTo ErrHandle
   
   Dim blnFlagQualifyOK As Boolean
   
'   If tender_data.GET_FLAG_QUALIFY = FLAG_Y Then
'      blnFlagQualifyOK = True
'   End If
   
   txtTenderNo.Locked = blnFlagQualifyOK
   txtTenderName.Locked = blnFlagQualifyOK
   mskTenderDate.Enabled = Not blnFlagQualifyOK
   cmdTenderDate.Enabled = Not blnFlagQualifyOK
   mskTenderTime.Enabled = Not blnFlagQualifyOK
   txtTenderPlace.Locked = blnFlagQualifyOK
   txtRemark.Locked = blnFlagQualifyOK
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFlagQualify")
   Err.Raise gErrhandler.LastErrNo, "SetFlagQualify", gErrhandler.LastErrMsg
End Sub

Private Sub ReArrangeOrderNo()
On Error GoTo ErrHandle

   Dim i As Integer
   
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, GRID_DATA.COL_SUPPLIER_ORDER_NO) = i
   Next
   
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RearrangeNo")
   Err.Raise gErrhandler.LastErrNo, "RearrangeNo", gErrhandler.LastErrMsg
End Sub

Private Sub ReArrangeFlagSelect(ByVal selectFlag As Boolean, ByVal rowDes As Integer)
On Error GoTo ErrHandle

   Dim i As Integer
   Dim curRow As Integer
   
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, GRID_DATA.COL_FLAG_SELECT) = 0
   Next
   
   mCArray.data(rowDes, GRID_DATA.COL_FLAG_SELECT) = IIf(selectFlag, 1, 0)
   
   curRow = grdData.row
   mCGridEx.Rebind
   grdData.row = curRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReArrangeFlagSelect")
   Err.Raise gErrhandler.LastErrNo, "ReArrangeFlagSelect", gErrhandler.LastErrMsg
End Sub

Private Function FormatSupplierTaxID(ByVal taxId As String) As String
On Error GoTo ErrHandle
   
   If Len(taxId) <> 13 Then GoTo BEFORE_EXIT
   
   Dim taxData(5) As String
   
   taxData(0) = Mid$(taxId, 1, 1)
   taxData(1) = Mid$(taxId, 2, 4)
   taxData(2) = Mid$(taxId, 6, 5)
   taxData(3) = Mid$(taxId, 11, 2)
   taxData(4) = Mid$(taxId, 13, 1)
   
   taxId = taxData(0) & "-" & taxData(1) & "-" & taxData(2) & "-" & _
           taxData(3) & "-" & taxData(4)

BEFORE_EXIT:
   FormatSupplierTaxID = taxId
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatSupplierTaxID")
   Err.Raise gErrhandler.LastErrNo, "FormatSupplierTaxID", gErrhandler.LastErrMsg
End Function

Private Sub ModifyGridData()
On Error GoTo ErrHandle
   
   Dim rowSelect As Integer
   
   Select Case FormDetailMode
      Case Enum_ScrMode.Add
         Dim pData(GRID_DATA.COL_COUNT) As String
         
         pData(GRID_DATA.COL_SUPPLIER_TAX_ID) = txtSupplierTaxID.Text
         pData(GRID_DATA.COL_SUPPLIER_NAME) = txtSupplierName.Text
         pData(GRID_DATA.COL_OFFER_AMT) = ""
         
         Select Case cboVat.ValueStr
            Case gVatType.IncVat
               pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
               
            Case gVatType.ExcVat
               pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.ExcVatShortName
               
            Case gVatType.NoVat
               pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.NoVatShortName
         End Select
         
         pData(GRID_DATA.COL_VAT_AMT) = ""
         pData(GRID_DATA.COL_FLAG_SELECT) = 0
'         pData(GRID_DATA.COL_SUPPLIER_ID) = tender_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID
         pData(GRID_DATA.COL_SUPPLIER_CODE) = txtSupplierCode.Text
         pData(GRID_DATA.COL_SUPPLIER_ADDR) = txtSupplierAddr.Text
         pData(GRID_DATA.COL_VAT_TYPE) = cboVat.ValueStr
         pData(GRID_DATA.COL_VAT_RATE) = txtVat.Text
'         pData(GRID_DATA.COL_FLAG_ARREAR) = FLAG_Y
         pData(GRID_DATA.COL_OFFER_AMT_NOVAT) = ""
         
         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
         
         rowSelect = mCArray.ItemCount
         
      Case Else
         If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
         
         rowSelect = grdData.row
         
'         If Not tender_data.GET_E6_SUPPLIER Is Nothing Then
'            If tender_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID <> "" Then _
'            mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_ID) = tender_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID
'         End If
         
         mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_TAX_ID) = txtSupplierTaxID.Text
         mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_NAME) = txtSupplierName.Text
         
         Select Case cboVat.ValueStr
            Case gVatType.IncVat
               mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
               
            Case gVatType.ExcVat
               mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.ExcVatShortName
               
            Case gVatType.NoVat
               mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.NoVatShortName
         End Select
         
         mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_CODE) = txtSupplierCode.Text
         mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_ADDR) = txtSupplierAddr.Text
         mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE) = cboVat.ValueStr
         mCArray(grdData.row, GRID_DATA.COL_VAT_RATE) = txtVat.Text
         
   End Select

   Call ReArrangeOrderNo
   
   grdData.row = rowSelect
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridData")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridData", gErrhandler.LastErrMsg
End Sub

Private Sub AfterGetData()
On Error GoTo ErrHandle
   
   Call SETUI
   
   FormDetailMode = Initial
   FormMode = Ready
   
   Call SetFormDetailMode(FormDetailMode)
   Call SetFormMode(FormMode)
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "AfterGetData")
    Err.Raise gErrhandler.LastErrNo, "AfterGetData", gErrhandler.LastErrMsg
End Sub

Private Sub SETUI(Optional ByVal typeUI As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   Select Case typeUI
      Case TYPE_UI.ALL
         Dim i As Integer
         Dim pData() As String
         Dim tmpData() As String

         txtTenderNo.Text = "(งท.) 240/60/2359"
         txtTenderName.Text = "จัดซื้อเครื่องใช้สำนักงาน ประจำปีงบประมาณ 2561"

         mskTenderDate = ThaiDate("2017-11-14", , True)
         mskTenderTime = "10.00"

         txtF101No.Text = "(งท.) 240/60/2359"
         txtF101Date.Text = ThaiDate("2017-11-14", , True)
         txtTenderPlace.Text = "กระทรวงการคลัง"
         txtRemark.Text = ""

         mCArray.Clear
         ReDim pData(GRID_DATA.COL_COUNT) As String

         pData(GRID_DATA.COL_SUPPLIER_ORDER_NO) = "1"
         pData(GRID_DATA.COL_SUPPLIER_TAX_ID) = FormatSupplierTaxID("6860575000558")
         pData(GRID_DATA.COL_SUPPLIER_NAME) = "บริษัท ฟูจิ ซีร็อกซ์ (ประเทศไทย) จำกัด"

         pData(GRID_DATA.COL_OFFER_AMT) = Format_Number("392000")
         pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
         pData(GRID_DATA.COL_VAT_RATE) = "7"
         pData(GRID_DATA.COL_FLAG_SELECT) = "0"

         pData(GRID_DATA.COL_TENDER_R_ID) = "1"

         pData(GRID_DATA.COL_SUPPLIER_ID) = "2"
         pData(GRID_DATA.COL_SUPPLIER_CODE) = "0026"
         pData(GRID_DATA.COL_SUPPLIER_ADDR) = "142  อินทามระ 22  ถ.สุทธิสารวินิจฉัย  ดินแดง  ห้วยขวาง"
         pData(GRID_DATA.COL_VAT_TYPE) = "Y"
         pData(GRID_DATA.COL_VAT_AMT) = Format_Number("27440")
         pData(GRID_DATA.COL_FLAG_ARREAR) = "Y"
         pData(GRID_DATA.COL_OFFER_AMT_NOVAT) = Format_Number("0")

         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT

         pData(GRID_DATA.COL_SUPPLIER_ORDER_NO) = "2"
         pData(GRID_DATA.COL_SUPPLIER_TAX_ID) = FormatSupplierTaxID("4856080006526")
         pData(GRID_DATA.COL_SUPPLIER_NAME) = "บ.แคนนอน มาร์เก็ตติ้ง(ไทยแลนด์)"


         pData(GRID_DATA.COL_OFFER_AMT) = Format_Number("424500")
         pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
         pData(GRID_DATA.COL_VAT_RATE) = "7"
         pData(GRID_DATA.COL_FLAG_SELECT) = "0"

         pData(GRID_DATA.COL_TENDER_R_ID) = "2"

         pData(GRID_DATA.COL_SUPPLIER_ID) = "5772"
         pData(GRID_DATA.COL_SUPPLIER_CODE) = "0022"
         pData(GRID_DATA.COL_SUPPLIER_ADDR) = "65/387 หมู่ที่ 6 ถนนเอกชัย แขวงบางบอน เขตบางบอน"
         pData(GRID_DATA.COL_VAT_TYPE) = "Y"
         pData(GRID_DATA.COL_VAT_AMT) = Format_Number("29715")
         pData(GRID_DATA.COL_FLAG_ARREAR) = "Y"
         pData(GRID_DATA.COL_OFFER_AMT_NOVAT) = Format_Number("0")

         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT

         pData(GRID_DATA.COL_SUPPLIER_ORDER_NO) = "3"
         pData(GRID_DATA.COL_SUPPLIER_TAX_ID) = FormatSupplierTaxID("0115547000255")
         pData(GRID_DATA.COL_SUPPLIER_NAME) = "บริษัท โรงงานอุตสาหกรรมกระดาษบางปะอิน จำกัด"


         pData(GRID_DATA.COL_OFFER_AMT) = Format_Number("391000")
         pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
         pData(GRID_DATA.COL_VAT_RATE) = "7"
         pData(GRID_DATA.COL_FLAG_SELECT) = "0"

         pData(GRID_DATA.COL_TENDER_R_ID) = "3"

         pData(GRID_DATA.COL_SUPPLIER_ID) = "5900"
         pData(GRID_DATA.COL_SUPPLIER_CODE) = "0017"
         pData(GRID_DATA.COL_SUPPLIER_ADDR) = "-"
         pData(GRID_DATA.COL_VAT_TYPE) = "Y"
         pData(GRID_DATA.COL_VAT_AMT) = Format_Number("27370")
         pData(GRID_DATA.COL_FLAG_ARREAR) = "Y"
         pData(GRID_DATA.COL_OFFER_AMT_NOVAT) = Format_Number("0")

         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT

'         For i = 1 To tender_data.GET_ARRAY_M.ItemCount
'            If Not tender_data.GetRowDataDetail(0, tmpData, i) Then GoTo BEFORE_EXIT
'            pData(GRID_DATA.COL_SUPPLIER_ORDER_NO) = tmpData(GET_TENDER.COL_SUPPLIER_ORDER_NO)
'            pData(GRID_DATA.COL_SUPPLIER_TAX_ID) = FormatSupplierTaxID(tmpData(GET_TENDER.COL_SUPPLIER_TAX_ID))
'            pData(GRID_DATA.COL_SUPPLIER_NAME) = tmpData(GET_TENDER.COL_SUPPLIER_NAME)
'            pData(GRID_DATA.COL_OFFER_AMT) = Format_Number(tmpData(GET_TENDER.COL_OFFER_AMT))
'
'            Select Case tmpData(GET_TENDER.COL_VAT_TYPE)
'               Case gVatType.IncVat
'                  pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
'
'               Case gVatType.ExcVat
'                  pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.ExcVatShortName
'
'               Case gVatType.NoVat
'                  pData(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.NoVatShortName
'            End Select
'
'            pData(GRID_DATA.COL_VAT_RATE) = tmpData(GET_TENDER.COL_VAT_RATE)
'            pData(GRID_DATA.COL_FLAG_SELECT) = IIf(tmpData(GET_TENDER.COL_FLAG_SELECT) = FLAG_Y, 1, 0)
'            pData(GRID_DATA.COL_TENDER_R_ID) = tmpData(GET_TENDER.COL_TENDER_R_ID)
'            pData(GRID_DATA.COL_SUPPLIER_ID) = tmpData(GET_TENDER.COL_SUPPLIER_ID)
'            pData(GRID_DATA.COL_SUPPLIER_CODE) = tmpData(GET_TENDER.COL_SUPPLIER_CODE)
'            pData(GRID_DATA.COL_SUPPLIER_ADDR) = tmpData(GET_TENDER.COL_SUPPLIER_ADDR)
'            pData(GRID_DATA.COL_VAT_TYPE) = tmpData(GET_TENDER.COL_VAT_TYPE)
'            pData(GRID_DATA.COL_VAT_AMT) = Format_Number(tmpData(GET_TENDER.COL_VAT_AMT))
'            pData(GRID_DATA.COL_FLAG_ARREAR) = tmpData(GET_TENDER.COL_FLAG_ARREAR)
'            pData(GRID_DATA.COL_OFFER_AMT_NOVAT) = tmpData(GET_TENDER.COL_OFFER_AMT_NOVAT)
'
'            If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
'         Next

         mCGridEx.Rebind
         
         txtCreateUser.Text = "ADMIN"
         txtCreateDatetime.Text = ThaiDate("2017-11-14 13:38:13", , True)
         txtUpdateUser.Text = "ADMIN"
         txtUpdateDatetime.Text = ThaiDate("2017-11-14 13:38:13", , True)

         Call SETUI(F101)
         Call SETUI(Grid)

      Case TYPE_UI.F101
         txtF101No.Text = "(งท.) 240/60/2359"
         txtF101Date.Text = ThaiDate("2017-11-14")
         
      Case TYPE_UI.SUPPLIER
'         txtSupplierCode.Text = tender_data.GET_ E6_SUPPLIER.GET_SUPPLIER_CODE
'         txtSupplierName.Text = tender_data.GET_E6_SUPPLIER.GET_SUPPLIER_NAME
'         txtSupplierAddr.Text = tender_data.GET_E6_SUPPLIER.GET_ADDRESS
'         txtSupplierTaxID.Text = FormatSupplierTaxID(tender_data.GET_E6_SUPPLIER.GET_TAX_ID)
         
      Case TYPE_UI.VAT
'         txtVAT.Text = tender_data.GET_E6_VAT.GET_VAT_RATE
      
      Case TYPE_UI.Grid
         If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
         
         txtSupplierCode.Text = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_CODE)
         txtSupplierName.Text = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_NAME)
         txtSupplierAddr.Text = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_ADDR)
         txtSupplierTaxID.Text = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_TAX_ID)
         
         txtVat.Text = mCArray.data(grdData.row, GRID_DATA.COL_VAT_RATE)
         Select Case mCArray.data(grdData.row, GRID_DATA.COL_VAT_TYPE)
            Case gVatType.IncVat
               cboVat.Text = gVatType.IncVatName
            Case gVatType.ExcVat
               cboVat.Text = gVatType.ExcVatName
            Case gVatType.NoVat
               cboVat.Text = gVatType.NoVatName
               txtVat.Text = ""
         End Select
            
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim isQualify As Boolean
   Dim pData(GRID_DATA.COL_COUNT) As String
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, GRID_DATA.COL_FLAG_SELECT) <> 0 Then
         isQualify = True
      End If
      
      pData(GRID_DATA.COL_TENDER_R_ID) = pData(GRID_DATA.COL_TENDER_R_ID) & _
      mCArray.data(i, GRID_DATA.COL_TENDER_R_ID) & "|"
      
      pData(GRID_DATA.COL_SUPPLIER_ORDER_NO) = pData(GRID_DATA.COL_SUPPLIER_ORDER_NO) & _
      mCArray.data(i, GRID_DATA.COL_SUPPLIER_ORDER_NO) & "|"
      
      pData(GRID_DATA.COL_SUPPLIER_ID) = pData(GRID_DATA.COL_SUPPLIER_ID) & _
      mCArray.data(i, GRID_DATA.COL_SUPPLIER_ID) & "|"
      
      pData(GRID_DATA.COL_FLAG_SELECT) = pData(GRID_DATA.COL_FLAG_SELECT) & _
      IIf(CBool(mCArray.data(i, GRID_DATA.COL_FLAG_SELECT)), "Y", "N") & "|"
      
      pData(GRID_DATA.COL_FLAG_ARREAR) = pData(GRID_DATA.COL_FLAG_ARREAR) & _
      mCArray.data(i, GRID_DATA.COL_FLAG_ARREAR) & "|"
      
      pData(GRID_DATA.COL_VAT_TYPE) = pData(GRID_DATA.COL_VAT_TYPE) & _
      mCArray.data(i, GRID_DATA.COL_VAT_TYPE) & "|"
      
      pData(GRID_DATA.COL_VAT_RATE) = pData(GRID_DATA.COL_VAT_RATE) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_VAT_RATE), 0) & "|"

      pData(GRID_DATA.COL_VAT_AMT) = pData(GRID_DATA.COL_VAT_AMT) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_VAT_AMT)) & "|"
      
      pData(GRID_DATA.COL_OFFER_AMT) = pData(GRID_DATA.COL_OFFER_AMT) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_OFFER_AMT)) & "|"
      
      pData(GRID_DATA.COL_OFFER_AMT_NOVAT) = pData(GRID_DATA.COL_OFFER_AMT_NOVAT) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_OFFER_AMT_NOVAT)) & "|"
   Next

'   tender_data.SET_TENDER_NO = txtTenderNo.Text
'   tender_data.SET_F101_NO = txtF101No.Text
'   tender_data.SET_TENDER_NAME = txtTenderName.Text
'   tender_data.SET_TENDER_TIME = IIf(mskTenderTime <> gConstMskTime, mskTenderTime, "")
'   tender_data.SET_TENDER_DATE = DateDMY2YMD(mskTenderDate)
'   tender_data.SET_TENDER_PLACE = txtTenderPlace.Text
'
'   tender_data.SET_REMARK = txtREMARK.Text
'   tender_data.SET_FLAG_QUALIFY = IIf(isQualify, FLAG_Y, FLAG_N)
'
'   tender_data.SET_REC_R_COUNT = mCArray.ItemCount
'
'   tender_data.SET_TENDER_R_ID = pData(GRID_DATA.COL_TENDER_R_ID)
'   tender_data.SET_SUPPLIER_ORDER_NO = pData(GRID_DATA.COL_SUPPLIER_ORDER_NO)
'   tender_data.SET_SUPPLIER_ID = pData(GRID_DATA.COL_SUPPLIER_ID)
'   tender_data.SET_FLAG_SELECT = pData(GRID_DATA.COL_FLAG_SELECT)
'   tender_data.SET_FLAG_ARREAR = pData(GRID_DATA.COL_FLAG_ARREAR)
'   tender_data.SET_VAT_TYPE = pData(GRID_DATA.COL_VAT_TYPE)
'   tender_data.SET_VAT_RATE = pData(GRID_DATA.COL_VAT_RATE)
'   tender_data.SET_VAT_AMT = pData(GRID_DATA.COL_VAT_AMT)
'   tender_data.SET_OFFER_AMT = pData(GRID_DATA.COL_OFFER_AMT)
'   tender_data.SET_OFFER_AMT_NOVAT = pData(GRID_DATA.COL_OFFER_AMT_NOVAT)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal typeUI As TYPE_UI = TYPE_UI.ALL, Optional ByVal notClearTenderNo As Boolean = False)
On Error GoTo ErrHandle

   Dim i As Integer
   
   Select Case typeUI
      Case TYPE_UI.Grid
         txtSupplierCode.Text = ""
         txtSupplierName.Text = ""
         txtSupplierAddr.Text = ""
         txtSupplierTaxID.Text = ""
         cboVat.TextClear
         txtVat.Text = ""

      Case Else
'         tender_data.SET_TENDER_ID = ""
'         tender_data.SET_DOC_STATUS = ""
         
         If Not notClearTenderNo Then txtTenderNo.Text = ""

         txtTenderName.Text = ""
         
         mskTenderDate = gConstMskDate
         mskTenderTime = gConstMskTime
         
         txtF101No.Text = ""
         txtF101Date.Text = ""
         txtTenderPlace.Text = ""
         txtRemark.Text = ""

         txtCreateUser.Text = ""
         txtCreateDatetime.Text = ""
         txtUpdateUser.Text = ""
         txtUpdateDatetime.Text = ""

         mCArray.Clear
         mCGridEx.Rebind

         Call ClearUI(Grid)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnHaveData As Boolean
   Dim blnFlagQualifyOK As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.Initial
         blnInit = True
      
      Case Enum_ScrMode.Add
         blnAdd = True
      
      Case Enum_ScrMode.edit
         blnEdit = True
      
      Case Enum_ScrMode.Ready
         blnReady = True
   End Select

   If mCArray.ItemCount > 0 Then blnHaveData = True
   
'   If tender_data.GET_FLAG_QUALIFY = FLAG_Y Then
'      blnFlagQualifyOK = True
'   End If
   
   txtTenderNo.Locked = False
   cmdTender.Enabled = blnInit Or blnReady
   txtTenderName.Locked = blnInit Or blnReady
   mskTenderDate.Enabled = blnAdd
   cmdTenderDate.Enabled = blnAdd
   mskTenderTime.Enabled = blnAdd
   
   txtF101No.Locked = Not blnAdd
   cmdF101.Enabled = blnAdd

   txtTenderPlace.Locked = blnInit Or blnReady
   txtRemark.Locked = blnInit Or blnReady

   cmdDetail.Enabled = (blnReady Or blnEdit) And blnHaveData
   grdData.Enabled = blnReady And blnHaveData

   cmdAdd.Enabled = blnInit Or blnReady
   cmdEdit.Enabled = blnReady
   cmdDelete.Enabled = blnReady
   cmdSearch.Enabled = blnInit Or blnReady
   cmdEditPrice.Enabled = blnReady And blnHaveData And Not blnFlagQualifyOK
   cmdSave.Enabled = blnAdd Or blnEdit
   cmdCancel.Enabled = blnAdd Or blnEdit
   cmdExit.Enabled = blnInit Or blnReady

   cmdAdd.Visible = Not blnEdit
   cmdEdit.Visible = blnEdit Or blnReady
   cmdDelete.Visible = blnReady
   cmdSearch.Visible = blnInit Or blnReady
   cmdEditPrice.Visible = blnReady And blnHaveData
   cmdSave.Visible = blnAdd Or blnEdit
   cmdCancel.Visible = blnAdd Or blnEdit
   cmdExit.Visible = blnInit Or blnReady

   Call SetDocStatus
   Call SetEnableServiceCode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormDetailMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnReady As Boolean
   Dim blnHaveData As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.Initial
         blnInit = True
      
      Case Enum_ScrMode.Add
         blnAdd = True
      
      Case Enum_ScrMode.Ready
         blnReady = True
   End Select
   
   If mCArray.ItemCount > 0 Then blnHaveData = True

   cmdAddDetail.Enabled = blnReady
   cmdEditDetail.Enabled = blnReady And blnHaveData
   cmdDeleteDetail.Enabled = blnReady And blnHaveData
   cmdConfirmDetail.Enabled = blnAdd
   cmdCancelDetail.Enabled = blnAdd
   
   cmdDetail.Enabled = Not blnAdd And blnHaveData
   
   cmdEditDetail.Visible = blnInit Or blnReady
   cmdDeleteDetail.Visible = blnInit Or blnReady
   cmdConfirmDetail.Visible = blnAdd
   cmdCancelDetail.Visible = blnAdd

   txtSupplierCode.Locked = blnInit Or (blnReady And Not blnHaveData)
   cmdSupplier.Enabled = blnAdd Or (blnReady And blnHaveData)
   cboVat.Enabled = blnAdd Or (blnReady And blnHaveData)
   txtVat.Locked = blnInit Or IIf(cboVat.Text = "", True, False)

   grdData.Enabled = Not blnAdd And blnHaveData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormDetailMode", gErrhandler.LastErrMsg
End Sub

Private Function LstTender() As Boolean
On Error GoTo ErrHandle
   
   LstTender = False
   
   Dim frmSrh As frmEMSSA66s
   Set frmSrh = New frmEMSSA66s

   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)

   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   SET_TENDER_NO = frmSrh.GET_TENDER_NO

   Set frmSrh = Nothing
   
   LstTender = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstTender")
   Err.Raise gErrhandler.LastErrNo, "LstTender", gErrhandler.LastErrMsg
End Function

Private Function LstTenderD(Optional ByVal fromEdit As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   LstTenderD = False
   
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
'   tender_data_d.SET_TENDER_ID = tender_data.GET_TENDER_ID
'   tender_data_d.SET_TENDER_R_ID = mCArray.data(grdData.row, GRID_DATA.COL_TENDER_R_ID)

'   If Not tender_service.LstTenderD(tender_data_d) Then GoTo BEFORE_EXIT
   gCurrAppPartType = gAppType.App_Part_Type_E
   Set frmDetail = New frmEMSSA67

   With frmDetail
      .SET_BLN_EDIT_PRICE = fromEdit
   '   .SET_TENDER_DATA = tender_data_d
      .SET_TENDER_R_ROW = grdData.row
      .CREATE_USER = txtCreateUser.Text
      .CREATE_DTM = txtCreateDatetime.Text
      .UPDATE_USER = txtUpdateUser.Text
      .UPDATE_DTM = txtUpdateDatetime.Text
      .TENDER_NO = txtTenderNo.Text
      .TENDER_DATE = mskTenderDate
      .TENDER_TIME = mskTenderTime
      .TENDER_NAME = txtTenderName.Text
      .TENDER_PLACE = txtTenderPlace.Text
      .REMARK = txtRemark.Text
      .F101_NO = txtF101No.Text
      .SUPPLIER_CODE = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_CODE)
      .supplier_name = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_NAME)
      .VAT_TYPE = mCArray.data(grdData.row, GRID_DATA.COL_VAT_TYPE_GRID)
      .VAT_RATE = mCArray.data(grdData.row, GRID_DATA.COL_VAT_RATE)
      .SET_PARENT_FORM = Me
   End With

   Call Openform_Child(frmDetail, , True)
   
   LstTenderD = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstTenderD")
   Err.Raise gErrhandler.LastErrNo, "LstTenderD", gErrhandler.LastErrMsg
End Function

Private Function DeleteTender() As Boolean
On Error GoTo ErrHandle
    
   DeleteTender = False
    
'   If Not tender_service.DelTender(tender_data) Then GoTo BEFORE_EXIT

   DeleteTender = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteTender")
   Err.Raise gErrhandler.LastErrNo, "DeleteTender", gErrhandler.LastErrMsg
End Function

Private Function GetTender() As Boolean
On Error GoTo ErrHandle
   
   GetTender = False
   
'   If Not tender_service.GetTender(tender_data) Then GoTo BEFORE_EXIT
   
   last_tender_no = GET_TENDER_NO
   
   GetTender = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetTender")
   Err.Raise gErrhandler.LastErrNo, "GetTender", gErrhandler.LastErrMsg
End Function

Private Function SaveTender() As Boolean
On Error GoTo ErrHandle
    
    SaveTender = False
        
        Select Case FormMode
            
            Case Enum_ScrMode.Add
'                If Not tender_service.InsTender(tender_data) Then GoTo BEFORE_EXIT
            
            Case Enum_ScrMode.edit
'                If Not tender_service.UpdTender(tender_data) Then GoTo BEFORE_EXIT
        
        End Select

    SaveTender = True
    
BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SaveTender")
    Err.Raise gErrhandler.LastErrNo, "SaveTender", gErrhandler.LastErrMsg
End Function

Private Function LstF101() As Boolean
On Error GoTo ErrHandle
   
   LstF101 = False
   
'   Dim frmSrh As frmEMSSB04
'   Set frmSrh = New frmEMSSB04
'
'   Call Load(frmSrh)
'   frmSrh.SET_BLN_TENDER = True
'   Call frmSrh.Show(vbModal)
'
'   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
'   tender_data.SET_F101_ID = frmSrh.GET_F101_ID
'   tender_data.SET_F101_NO = frmSrh.GET_F101_NO
'   tender_data.SET_F101_DATE = frmSrh.GET_F101_DATE
'
'   Set frmSrh = Nothing
   
   LstF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF101")
   Err.Raise gErrhandler.LastErrNo, "LstF101", gErrhandler.LastErrMsg
End Function

Private Function GetF101(ByVal F101_NO As String) As Boolean
On Error GoTo ErrHandle
   
   GetF101 = False
   
'   If Not tender_service.GetF101(F101_NO, tender_data) Then GoTo BEFORE_EXIT
   
   GetF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Private Function GetVat() As Boolean
On Error GoTo ErrHandle

   GetVat = False
   
   Dim vatDate As String
   vatDate = DateDMY2YMD(mskTenderDate)
   
'   If Not tender_service.GetVat(vatDate, tender_data) Then GoTo BEFORE_EXIT
   
   GetVat = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetVat")
   Err.Raise gErrhandler.LastErrNo, "GetVat", gErrhandler.LastErrMsg
End Function

Private Function LstSupplier() As Boolean
On Error GoTo ErrHandle
   
   LstSupplier = False
   
'   Dim frmSrh As frmACCL005
'   Set frmSrh = New frmACCL005
'
'   Call Load(frmSrh)
'   Call frmSrh.Show(vbModal)
'
'   If Not frmSrh.P_SELECTED Then GoTo BEFORE_EXIT
'   txtSupplierCode.Text = frmSrh.P_SUPPLIER_CODE
   
   LstSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstSupplier")
   Err.Raise gErrhandler.LastErrNo, "LstSupplier", gErrhandler.LastErrMsg
End Function

Private Function GetSupplier(ByVal SUPPLIER_NO As String) As Boolean
On Error GoTo ErrHandle
   
   GetSupplier = False
   
'   If Not tender_service.GetSupplier(SUPPLIER_NO, tender_data) Then GoTo BEFORE_EXIT
   
   GetSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Private Function ValidateForm() As Boolean
On Error GoTo ErrHandle
   
   ValidateForm = False
   
'   Dim i As Integer
'
'   If Not AccValidate_Lengh(txtTenderNo.Text, lblTenderNo.Caption, 1, 50, True, True) Then
'      mLock.UnlockUI
'      If txtTenderNo.Enabled And txtTenderNo.Visible Then
'         txtTenderNo.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not AccValidate_Lengh(txtTenderName.Text, lblTenderName.Caption, 1, 250, True, True) Then
'      mLock.UnlockUI
'      If txtTenderName.Enabled And txtTenderName.Visible Then
'         txtTenderName.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not AccValidate_Date(mskTenderDate.Text, Label6.Caption, True, True) Then
'      mLock.UnlockUI
'      If mskTenderDate.Enabled And mskTenderDate.Visible Then
'         mskTenderDate.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not ValidateTime Then GoTo BEFORE_EXIT
'
'   If Not AccValidate_Lengh(txtF101No.Text, lblF101.Caption, 1, 20, True, True) Then
'      mLock.UnlockUI
'      If txtF101No.Enabled And txtF101No.Visible Then
'         txtF101No.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If tender_data.GET_F101_ID = "" Then
'      Call MsgBox(GetMsg(Missing_Data, "อ้างอิง พ.1-01 เลขที่") _
'                        , vbExclamation _
'                        , MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtF101No.Enabled And txtF101No.Visible Then
'         txtF101No.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not AccValidate_Date_Compare(mskTenderDate.Text, txtF101Date.Text, Label6.Caption, "วันที่อ้างอิง พ.1-01", DATECMP_LESSER) Then
'      mLock.UnlockUI
'      If mskTenderDate.Enabled And mskTenderDate.Visible Then
'         mskTenderDate.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not AccValidate_Lengh(txtTenderPlace.Text, lblTenderPlace.Caption, 1, 250, True, True) Then
'      mLock.UnlockUI
'      If txtTenderPlace.Enabled And txtTenderPlace.Visible Then
'         txtTenderPlace.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If mCArray.ItemCount = 0 Then
'      Call MsgBox("กรุณากรอกข้อมูลผู้เสนอประกวดราคา", vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If cmdAddDetail.Enabled And cmdAddDetail.Visible Then
'         cmdAddDetail.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If

   ValidateForm = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateForm")
   Err.Raise gErrhandler.LastErrNo, "ValidateForm", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
   
   ValidateDetail = False
   
'   Dim i As Integer
'   Dim supplierID As String
'
'   If Not tender_data.GET_E6_SUPPLIER Is Nothing Then
'      supplierID = tender_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID
'   End If
'
'   Select Case FormDetailMode
'      Case Enum_ScrMode.Add
'         If supplierID = "" Then
'            Call MsgBox(GetMsg(Missing_Data, "รหัสผู้เสนอราคาประกวด"), vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            txtSupplierCode.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'
'      Case Else
'         If txtSupplierName.Text = "" Or txtSupplierAddr.Text = "" Then
'            Call MsgBox(GetMsg(Missing_Data, "รหัสผู้เสนอราคาประกวด"), vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            txtSupplierCode.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'   End Select
'
'   If supplierID <> "" Then
'      For i = 1 To mCArray.ItemCount
'         If FormDetailMode <> Ready Or i <> grdData.row Then
'            If supplierID = mCArray.data(i, GRID_DATA.COL_SUPPLIER_ID) Then
'               Call MsgBox(GetMsg(Duplicate_Data, "รหัสผู้เสนอราคาประกวด"), vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
'         End If
'      Next
'   End If
'
'   If cboVAT.ValueStr = "" Then
'      Call MsgBox(GetMsg(Missing_Data, "ประเภทภาษี"), vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If cboVAT.Enabled And cboVAT.Visible Then
'         cboVAT.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   Select Case cboVAT.ValueStr
'      Case gVatType.IncVat, gVatType.ExcVat
'         If Not AccValidate_Number(txtVAT.Text, "อัตราภาษี", True, True) Then
'            mLock.UnlockUI
'            If txtVAT.Enabled And txtVAT.Visible Then
'               txtVAT.SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
'   End Select

   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateTime() As Boolean
On Error GoTo ErrHandle

   ValidateTime = False
   
   Dim isInValid As Boolean
   Dim msgError As String
   Dim msgEx As String
   Dim timeHourData As String
   Dim timeMinData As String
   
   If mskTenderTime <> gConstMskTime Then
      timeHourData = Left$(mskTenderTime.Text, 2)
      timeMinData = Right$(mskTenderTime.Text, 2)
      
      If Not IsNumeric(timeHourData) Then
         isInValid = True
         msgError = " รูปแบบชั่วโมง "
         GoTo BEFORE_EXIT
      End If
      
      If CInt(timeHourData) > 23 Then
         isInValid = True
         msgError = " รูปแบบชั่วโมง "
         msgEx = " จำนวนชั่วโมงต้องไม่มากกว่า 23 ชั่วโมง "
         GoTo BEFORE_EXIT
      Else
         
'      If CInt(timeHourData) = 24 Then
'         mskTenderTime.Text = "00." & Right$(mskTenderTime.Text, 2)
'      End If
      
      End If
      
      If Not IsNumeric(timeMinData) Then
         isInValid = True
         msgError = " รูปแบบนาที "
         GoTo BEFORE_EXIT
      End If
      
      If CInt(timeMinData) > 59 Then
         isInValid = True
         msgError = " รูปแบบนาที "
         msgEx = " จำนวนนาทีต้องไม่มากกว่า 59 นาที "
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateTime = True

BEFORE_EXIT:
   
   If isInValid Then
      Call MsgBox(GetMsg(Invalid_Data, Label7.Caption & _
                         msgError, msgEx) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskTenderTime.Enabled And mskTenderTime.Visible Then
         mskTenderTime.SetFocus
      End If
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateTime")
   Err.Raise gErrhandler.LastErrNo, "ValidateTime", gErrhandler.LastErrMsg
End Function

Private Sub CalculateVat(ByVal rowSelect As String)
On Error GoTo ErrHandle

   Dim vatAmt As Double
   Dim vatRate As Integer
   Dim totOffer As Double
   Dim totOfferNoVat As Double
   
   vatRate = val(mCArray.data(rowSelect, GRID_DATA.COL_VAT_RATE))
   totOffer = val(UnFormat_Number(mCArray.data(rowSelect, GRID_DATA.COL_OFFER_AMT)))
   totOfferNoVat = totOffer
   
   Select Case mCArray.data(rowSelect, GRID_DATA.COL_VAT_TYPE)
      Case gVatType.IncVat
         vatAmt = Round(totOffer * (vatRate / (100 + vatRate)), 2)
         totOfferNoVat = totOffer - vatAmt
      
      Case gVatType.ExcVat
         vatAmt = Round(totOffer * (vatRate / 100), 2)
         
      Case gVatType.NoVat
         vatAmt = 0
   End Select
   
   mCArray.data(rowSelect, GRID_DATA.COL_VAT_AMT) = Format_Number(vatAmt)
   mCArray.data(rowSelect, GRID_DATA.COL_OFFER_AMT_NOVAT) = totOfferNoVat
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateVat")
   Err.Raise gErrhandler.LastErrNo, "CalculateVat", gErrhandler.LastErrMsg
End Sub

Private Sub cboVAT_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case cboVat.ValueStr
      Case gVatType.IncVat, gVatType.ExcVat
         If txtVat.Text <> "" Then
            If CInt(txtVat.Text) = 0 Then
               If Not GetVat Then GoTo BEFORE_EXIT
               Call SETUI(VAT)
            End If
         Else
            If Not GetVat Then GoTo BEFORE_EXIT
            Call SETUI(VAT)
         End If
         txtVat.Locked = False
         
      Case gVatType.NoVat
         txtVat.Text = ""
         txtVat.Locked = True
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboVat_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTenderDate_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskTenderDate)
   Call SetHighLightMaskEdBox(mskTenderDate)
   mLock.UnlockUI
   mskTenderDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTenderDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditPrice_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not LstTenderD(True) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditPrice_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not LstTenderD Then GoTo BEFORE_EXIT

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

Private Sub cmdF101_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not LstF101 Then GoTo BEFORE_EXIT
   Call SETUI(F101)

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

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If FormMode <> edit Then GoTo BEFORE_EXIT
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   If grdData.COL - 1 <> GRID_DATA.COL_FLAG_SELECT Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim msg As String
   Dim selectFlag As Boolean
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, GRID_DATA.COL_FLAG_ARREAR) = "Y" Then GoTo BEFORE_EXIT
   Next
   
   selectFlag = CBool(mCArray.data(grdData.row, GRID_DATA.COL_FLAG_SELECT))
   
   If Not selectFlag Then
      msg = "ต้องการเลือก " & txtSupplierName.Text & " หรือไม่"
   Else
      msg = "ต้องการยกเลิกการเลือก " & txtSupplierName.Text & " ใช่หรือไม่"
   End If
   
   If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
'   tender_data.SET_FLAG_QUALIFY = IIf(Not selectFlag, FLAG_Y, FLAG_N)
   
   Call ReArrangeFlagSelect(Not selectFlag, grdData.row)
   Call SetDetailByStatus
   Call SetFlagQualify
   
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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim blnLockVat As Boolean
   
   Call SETUI(Grid)
   
   If FormMode = Initial Or FormMode = Ready Then blnLockVat = True
   txtVat.Locked = blnLockVat Or IIf(cboVat.ValueStr = gVatType.NoVat, True, False)
   
   If FormMode = edit Then Call SetDetailByStatus
   
'   If tender_data.GET_E6_SUPPLIER Is Nothing Then GoTo BEFORE_EXIT
'   tender_data.GET_E6_SUPPLIER.SET_SUPPLIER_ID = ""
   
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

Private Sub cmdTender_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not LstTender Then GoTo BEFORE_EXIT
   If Not GetTender Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTender_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not LstTender() Then GoTo BEFORE_EXIT
   If Not GetTender() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub txtF101No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If txtF101Date.Text <> "" Then txtF101Date.Text = ""
'   tender_data.SET_F101_ID = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
'   If Not AccValidate_Lengh(txtF101No.Text, lblF101.Caption, 1, 20, True, False) Then
'      mLock.UnlockUI
'      If txtF101No.Enabled And txtF101No.Visible Then
'         txtF101No.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Not GetF101(txtF101No.Text) Then GoTo BEFORE_EXIT
   Call SETUI(F101)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtSupplierName.Text = ""
   txtSupplierAddr.Text = ""
   txtSupplierTaxID.Text = ""
'   If tender_data.GET_E6_SUPPLIER Is Nothing Then GoTo BEFORE_EXIT
'   tender_data.GET_E6_SUPPLIER.SET_SUPPLIER_ID = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplier_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
'   If Not AccValidate_Lengh(txtSupplierCode.Text, lblSupplierCode.Caption, 1, 4, True, False) Then
'      mLock.UnlockUI
'      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
'         txtSupplierCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If

   If Not GetSupplier(txtSupplierCode.Text) Then GoTo BEFORE_EXIT
   Call SETUI(SUPPLIER)
   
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

Private Sub txtTenderNo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If FormMode <> Initial And FormMode <> Ready Then GoTo BEFORE_EXIT
'   If tender_data.GET_TENDER_ID = "" Then GoTo BEFORE_EXIT
   Call ClearUI(ALL, True)
   FormMode = Initial
   Call SetFormMode(FormMode)
   Call SetDocStatus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTenderNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTenderNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If FormMode <> Initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      mLock.UnlockUI
      If txtTenderNo.Enabled And txtTenderNo.Visible Then
         txtTenderNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Not AccValidate_Lengh(txtTenderNo.Text, lblTenderNo.Caption, 1, 50, True, False) Then
'      mLock.UnlockUI
'      If txtTenderNo.Enabled And txtTenderNo.Visible Then
'         txtTenderNo.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
'   tender_data.SET_TENDER_NO = txtTenderNo.Text
   If Not GetTender() Then GoTo BEFORE_EXIT
   Call AfterGetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTenderNo_KeyPress")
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

   Call ClearUI
   
   FormMode = Add
   Call SetFormMode(FormMode)
   
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   
   mLock.UnlockUI
   If txtTenderNo.Visible And txtTenderNo.Enabled Then
      txtTenderNo.SetFocus
   End If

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

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearUI(Grid)
   cboVat.listindex = 0
   If Not GetVat Then GoTo BEFORE_EXIT
   Call SETUI(VAT)
   FormDetailMode = Add
   Call SetFormDetailMode(FormDetailMode)
   mLock.UnlockUI
   If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
      txtSupplierCode.SetFocus
   End If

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearUI
   
   If FormMode <> edit Then
      FormDetailMode = Initial
      Call SetFormDetailMode(FormDetailMode)
      
      FormMode = Initial
      Call SetFormMode(FormMode)
      
      GoTo BEFORE_EXIT
   End If
   
'   tender_data.SET_TENDER_NO = last_tender_no
   If Not GetTender() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearUI(Grid)
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   
   Call SETUI(Grid)
   Call SetDetailByStatus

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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   Call ModifyGridData
   Call ClearUI(Grid)
   
   cboVat.listindex = 0
   txtVat.Locked = False
   
   If Not GetVat Then GoTo BEFORE_EXIT
   Call SETUI(VAT)
   
'   tender_data.GET_E6_SUPPLIER.SET_SUPPLIER_ID = ""
   
   mLock.UnlockUI
   If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
      txtSupplierCode.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteTender() Then GoTo BEFORE_EXIT
   Call ClearUI
   
   FormDetailMode = Initial
   Call SetFormDetailMode(FormDetailMode)
   
   FormMode = Initial
   Call SetFormMode(FormMode)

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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If grdData.row = 0 And mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim rowSelect As Integer
   
   rowSelect = grdData.row
   
   Call ClearUI(Grid)
   Call mCArray.Remove(grdData.row)
   Call ReArrangeOrderNo
   
   If rowSelect > mCArray.ItemCount Then grdData.row = mCArray.ItemCount
   grdData.row = rowSelect
   
   Call SETUI(Grid)
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   Call SetDetailByStatus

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   FormMode = edit
   Call SetFormMode(FormMode)
   
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   Call SetDetailByStatus
   Call SetFlagQualify
   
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim currRow As Integer
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   currRow = grdData.row
   Call ModifyGridData
   grdData.row = currRow
   
   Call SETUI(Grid)
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Call GetUI
   
   If Not SaveTender Then GoTo BEFORE_EXIT
   If Not GetTender() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not LstSupplier Then GoTo BEFORE_EXIT
   If Not GetSupplier(txtSupplierCode.Text) Then GoTo BEFORE_EXIT
   Call SETUI(SUPPLIER)
   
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

Private Sub frmDetail_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim rowSelect As Integer
   
   If FormMode <> Ready Then GoTo BEFORE_EXIT
   
'   If frmDetail.GET_BLN_EDIT_PRICE Then
'      rowSelect = frmDetail.GET_TENDER_R_ROW
'      If frmDetail.GET_NO_ARREAR Then
'         mCArray.data(rowSelect, GRID_DATA.COL_FLAG_ARREAR) = FLAG_N
'      Else
'         mCArray.data(rowSelect, GRID_DATA.COL_FLAG_ARREAR) = FLAG_Y
'      End If
'
'      If frmDetail.GET_SAVE Then
'         mCArray.data(rowSelect, GRID_DATA.COL_OFFER_AMT) = _
'         Format_Number(frmDetail.GET_TENDER_DATA.GET_OFFER_AMT)
'         mCArray.data(rowSelect, GRID_DATA.COL_OFFER_AMT_NOVAT) = _
'         UnFormat_Number(frmDetail.GET_TENDER_DATA.GET_OFFER_AMT)
'
'         Call CalculateVat(rowSelect)
'      End If
'
'      mCGridEx.Rebind
'      grdData.row = rowSelect
'
'      Call SetDetailByStatus
'
'      FormDetailMode = Initial
'      Call SetFormDetailMode(FormDetailMode)
'   End If

'   Set frmDetail = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmDetail_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Call Me.Hide
   RaiseEvent UnloadForm
   Call Unload(Me)
End Sub

Private Sub Form_Unload(CANCEL As Integer)
   Set mLock = Nothing
'   Set tender_service = Nothing
'   Set tender_data = Nothing
'   Set tender_data_d = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
End Sub
