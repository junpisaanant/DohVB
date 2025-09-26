VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS104 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.ComboSelect cboExpItem 
      Height          =   315
      Left            =   5670
      TabIndex        =   39
      Top             =   6750
      Visible         =   0   'False
      Width           =   1485
      _ExtentX        =   2619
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
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2740
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin EMS_Control.SmartTab SmtTab 
         Height          =   555
         Left            =   90
         TabIndex        =   63
         Top             =   1740
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   979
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
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1605
         Left            =   90
         TabIndex        =   31
         Top             =   120
         Width           =   11535
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียด"
            Height          =   315
            Left            =   3480
            TabIndex        =   40
            Top             =   1200
            Width           =   1335
         End
         Begin VB.OptionButton OptRefDoc 
            BackColor       =   &H00FFFFFF&
            Caption         =   "พ.1-01"
            Height          =   345
            Index           =   1
            Left            =   7170
            TabIndex        =   8
            Top             =   480
            Width           =   1455
         End
         Begin VB.OptionButton OptRefDoc 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบสำคัญจ่าย"
            Height          =   345
            Index           =   0
            Left            =   5310
            TabIndex        =   7
            Top             =   480
            Width           =   1635
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   2760
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   480
            Width           =   375
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   90
            Width           =   1395
         End
         Begin VB.CommandButton cmdAddF101 
            Caption         =   "สร้าง พ.1-01 ใหม่"
            Height          =   375
            Left            =   9690
            TabIndex        =   10
            Top             =   810
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   6090
            TabIndex        =   3
            Top             =   120
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1560
            TabIndex        =   5
            Top             =   480
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   6495
            TabIndex        =   4
            Top             =   135
            Width           =   3750
            _ExtentX        =   6615
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   5340
            TabIndex        =   2
            Top             =   135
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF101 
            Height          =   315
            Left            =   1560
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   840
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Left            =   1560
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1875
            _ExtentX        =   3307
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
         Begin EMS.SmartTextBox txtAmt 
            Height          =   315
            Left            =   7890
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   840
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox mskDateF101 
            Height          =   315
            Left            =   5340
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   840
            Width           =   1305
            _ExtentX        =   2302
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
         Begin VB.CommandButton cmdF101 
            Caption         =   "..."
            CausesValidation=   0   'False
            Height          =   315
            Left            =   3480
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   840
            Width           =   375
         End
         Begin VB.Label lblDateF101 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4395
            TabIndex        =   38
            Top             =   840
            Width           =   810
         End
         Begin VB.Label lblAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6990
            TabIndex        =   37
            Top             =   840
            Width           =   765
         End
         Begin VB.Label lblReqNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเบิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   36
            Top             =   1200
            Width           =   975
         End
         Begin VB.Label lblF101 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-01"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   570
            TabIndex        =   35
            Top             =   840
            Width           =   855
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   4485
            TabIndex        =   34
            Top             =   180
            Width           =   720
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   330
            TabIndex        =   33
            Top             =   120
            Width           =   1095
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   405
            TabIndex        =   32
            Top             =   480
            Width           =   1020
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   495
         Left            =   120
         TabIndex        =   22
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9540
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   90
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   30
            Top             =   60
            Width           =   735
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   29
            Top             =   60
            Width           =   915
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   28
            Top             =   60
            Width           =   855
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   27
            Top             =   60
            Width           =   555
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Height          =   4095
         Index           =   0
         Left            =   90
         TabIndex        =   41
         Top             =   2160
         Width           =   11505
         Begin GridEX20.GridEX grdData 
            Height          =   1695
            Left            =   90
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   210
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   2990
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            ContScroll      =   -1  'True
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
            FormatStyle(1)  =   "frmACCS104.frx":0000
            FormatStyle(2)  =   "frmACCS104.frx":015C
            FormatStyle(3)  =   "frmACCS104.frx":020C
            FormatStyle(4)  =   "frmACCS104.frx":02C0
            FormatStyle(5)  =   "frmACCS104.frx":0398
            FormatStyle(6)  =   "frmACCS104.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmACCS104.frx":0530
         End
         Begin EMS.SmartTextBox txtTotalAmt 
            Height          =   315
            Left            =   9480
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   1950
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   1
            NoChange        =   -1  'True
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
         Begin VB.Frame Frame4 
            BackColor       =   &H00E8EFE0&
            Height          =   1755
            Left            =   90
            TabIndex        =   42
            Top             =   2280
            Width           =   11325
            Begin VB.CommandButton cmdEditList 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   54
               Top             =   615
               Width           =   1335
            End
            Begin VB.CommandButton cmdSaveList 
               Caption         =   "บันทึกรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   53
               Top             =   600
               Width           =   1335
            End
            Begin VB.CommandButton cmdCancelList 
               Caption         =   "ยกเลิกรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   52
               Top             =   990
               Width           =   1335
            End
            Begin VB.CommandButton cmdAddList 
               Caption         =   "เพิ่มรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   46
               Top             =   240
               Width           =   1335
            End
            Begin VB.CommandButton cmdDelList 
               Caption         =   "ลบรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   45
               Top             =   990
               Width           =   1335
            End
            Begin VB.CommandButton cmdAccount 
               Caption         =   "..."
               Height          =   315
               Left            =   2280
               TabIndex        =   44
               Top             =   240
               Width           =   345
            End
            Begin EMS.SmartTextBox txtBudgetType 
               Height          =   315
               Left            =   6900
               TabIndex        =   43
               TabStop         =   0   'False
               Top             =   600
               Width           =   2445
               _ExtentX        =   4313
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   9999999999999.99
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
            Begin EMS.SmartTextBox txtBalance 
               Height          =   315
               Left            =   1530
               TabIndex        =   47
               TabStop         =   0   'False
               Top             =   960
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   9999999999999.99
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
               Left            =   1530
               TabIndex        =   48
               Top             =   1320
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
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
            Begin EMS.SmartTextBox txtAccCode 
               Height          =   315
               Left            =   1530
               TabIndex        =   49
               Top             =   240
               Width           =   690
               _ExtentX        =   1217
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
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
            Begin EMS.SmartTextBox txtAccName 
               Height          =   315
               Left            =   2700
               TabIndex        =   50
               TabStop         =   0   'False
               Top             =   240
               Width           =   6645
               _ExtentX        =   11721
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
            Begin EMS.SmartTextBox txtExpName 
               Height          =   315
               Left            =   1530
               TabIndex        =   51
               TabStop         =   0   'False
               Top             =   600
               Width           =   3945
               _ExtentX        =   6959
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
            Begin EMS.SmartTextBox txtRefData 
               Height          =   315
               Left            =   5130
               TabIndex        =   82
               Top             =   1320
               Width           =   4215
               _ExtentX        =   10610
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   10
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
            Begin VB.Label lblRefData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ข้อมูลอ้างอิง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4320
               TabIndex        =   83
               Top             =   1320
               Width           =   780
            End
            Begin VB.Label lblBalance 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "งบประมาณคงเหลือ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   90
               TabIndex        =   59
               Top             =   960
               Width           =   1305
            End
            Begin VB.Label lblAmount 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงิน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   630
               TabIndex        =   58
               Top             =   1320
               Width           =   765
            End
            Begin VB.Label lblAccCode 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสบัญชี"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   765
               TabIndex        =   57
               Top             =   240
               Width           =   630
            End
            Begin VB.Label lblType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รายการค่าใช้จ่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   210
               TabIndex        =   56
               Top             =   600
               Width           =   1185
            End
            Begin VB.Label lblBudgetType 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทงบประมาณ"
               Height          =   285
               Left            =   5550
               TabIndex        =   55
               Top             =   600
               Width           =   1395
            End
         End
         Begin VB.Label lblTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9090
            TabIndex        =   62
            Top             =   1950
            Width           =   285
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Height          =   4095
         Index           =   1
         Left            =   90
         TabIndex        =   64
         Top             =   2160
         Width           =   11505
         Begin EMS.SmartTextBox txtPlan 
            Height          =   315
            Left            =   3690
            TabIndex        =   73
            Top             =   300
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin VB.Frame Frame1 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ข้อมูลการลงนาม"
            Height          =   1875
            Left            =   150
            TabIndex        =   65
            Top             =   2010
            Width           =   11205
            Begin VB.CommandButton cmdCalen 
               Enabled         =   0   'False
               Height          =   315
               Index           =   1
               Left            =   4740
               Style           =   1  'Graphical
               TabIndex        =   79
               Top             =   1260
               Width           =   375
            End
            Begin EMS.ComboSelect cboName 
               Height          =   315
               Left            =   3540
               TabIndex        =   78
               Top             =   360
               Width           =   3525
               _ExtentX        =   6218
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
            Begin EMS.SmartTextBox txtPosition 
               Height          =   315
               Left            =   3540
               TabIndex        =   77
               Top             =   810
               Width           =   3525
               _ExtentX        =   6218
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   1
               Left            =   3540
               TabIndex        =   80
               Top             =   1260
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อผู้ควบคุมงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1860
               TabIndex        =   72
               Top             =   360
               Width           =   1575
            End
            Begin VB.Label lblPosition 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งผู้ควบคุมงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1455
               TabIndex        =   71
               Top             =   810
               Width           =   1980
            End
            Begin VB.Label lblBudgetDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ลงนามผู้ควบคุมงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1275
               TabIndex        =   70
               Top             =   1290
               Width           =   2160
            End
         End
         Begin EMS.SmartTextBox txtMoneyCode 
            Height          =   315
            Left            =   3690
            TabIndex        =   74
            Top             =   1560
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtFundCode 
            Height          =   315
            Left            =   3690
            TabIndex        =   75
            Top             =   1140
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtProject 
            Height          =   315
            Left            =   3690
            TabIndex        =   76
            Top             =   720
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblProject 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งาน / โครงการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2535
            TabIndex        =   69
            Top             =   720
            Width           =   1050
         End
         Begin VB.Label lblFundCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ต้นทุน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2790
            TabIndex        =   68
            Top             =   1140
            Width           =   795
         End
         Begin VB.Label lblMoneyCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "แหล่งของเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2670
            TabIndex        =   67
            Top             =   1560
            Width           =   915
         End
         Begin VB.Label lblPlan 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "แผนงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2970
            TabIndex        =   66
            Top             =   300
            Width           =   615
         End
      End
      Begin VB.Label lblUseFlag 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   7440
         TabIndex        =   81
         Top             =   1710
         Width           =   3660
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS104"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS104"
Private Const SCREEN_ID = gA1_FORM_RESERVE_MONEY_CODE
Private Const TITLE_NAME = "กันเงินงบประมาณ"
Private Const DEBIT_DESC = "หักเงินงบประมาณแล้ว"
Private Const MENU_NAME_1  As String = "รายการค่าใช้จ่าย"
Private Const MENU_NAME_2  As String = "ข้อมูลการลงนาม"

Private CountAct As Long
Private rowCount_Ins As Long

Public Event UnloadForm()

Private Enum COL
      C_ACC_CODE = 0
      C_ACC_NAME
      C_EXP_NAME
      C_BUDGET_TYPE
      C_RESERVE_AMT
      C_RESERVE_D_ID
      C_ACC_ID
      C_EXP_ID
      C_EXP_D_ID
      C_AVAIBLE_AMOUNT
      C_REMARK
      C_COUNT
End Enum

Private Enum COL_EXP
      C_EXP_NAME = 0
      C_AVI_MONEY
      C_EXP_ID
      C_EXP_D_ID
      C_BUDGET_TYPE
      C_COUNT
End Enum

Private Enum COL_ACC
      C_ACC_CODE = 0
      C_ACC_NAME
      C_ACC_ID
      C_COUNT
End Enum

Private mExpSelectedRow As Long

Private lstMode As String
Private grdRow As Long

Private s_BUDGET_YEAR As String
Private s_ORG_FULLCODE As String
Private s_ORG_NAME As String
Private s_RESERVE_DATE As String
Private s_F101_ID As String
Private s_E6_F101_ID As String
Private s_E10_F101_ID As String
Private s_E11_F101_ID As String
Private s_TOTAL_AMT As String
Private s_DOC_STATUS As String
Private s_CREATE_USER As String
Private s_CREATE_DATETIME As String
Private s_UPDATE_USER As String
Private s_UPDATE_DATETIME As String
Private s_F101_NO As String
Private s_F101_DATE As String
Private s_REQUEST_NO As String
Private s_F101_AMT As String
Private s_DETAIL_COUNT As String
Private s_ACC_ID As String
Private s_EXP_ID As String
Private s_EXP_D_ID As String
Private s_BALANCE As String
Private s_PV_ID As String
Private s_REF_TYPE As String
Private s_PV_NO As String
Private s_PV_DATE As String
Private s_PV_TYPE As String

Private indexCbo As Long
Private m_REQ_NO As String
Private m_ACC_ID As String
Private s_RESERVE_ID As String
Private m_F101_DATE As String
Private m_TOTAL_AMT As String
Private m_F101_ID As String
Private m_F101_NO As String
Private m_F101_TYPE As String
Private m_Org_Code As String
Private smode As String
Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String

Dim blnEOF As Boolean

Private frm102_update As Boolean

Private bMachineDo As Boolean

Private iMode As Enum_ScrMode
Private iDMode As Enum_ScrMode

Private m_FLAG As Boolean
Private mBlnDataFromOtherFrm As Boolean

Private clsExp As clsExpense
Private clsExpData As clsExpenseData
Private optFlag As Integer

Private Const E6_P101_OPTION As String = "A"
Private Const E10_P101_OPTION As String = "B"

Private Const MONEY_CODE As String = "26000"

Public Property Let P_FLAG(pFlag As Boolean)
On Error GoTo ErrHandle

   m_FLAG = pFlag
   mBlnDataFromOtherFrm = pFlag
   If m_FLAG = True Then
      cmdAddF101.tag = "0"
      optRefDoc(1).value = True
      smode = "add"
      iMode = Add
      Call SetMode(Me, iMode)
      Call SetListMode(Initial)
      Call SetLocalMode(Add)
'''      cboBudgetYear.Enabled = True
      mskDate(0).Enabled = True
      cmdCalen(0).Enabled = True
   End If

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_FLAG")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_BUDGET_YEAR(pData As String)
On Error GoTo ErrHandle

bMachineDo = True
   cboBudgetYear.text = pData
bMachineDo = False

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_BUDGET_YEAR")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_REQ_NO(P_REQ_NO As String)
On Error GoTo ErrHandle

   m_REQ_NO = P_REQ_NO
   txtReqNo.text = m_REQ_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_REQ_NO")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_F101_NO(P_F101_NO As String)
On Error GoTo ErrHandle

bMachineDo = True
   m_F101_NO = P_F101_NO
   txtF101.text = m_F101_NO

bMachineDo = False

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_F101_NO")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_F101_DATE(P_F101_DATE As String)
On Error GoTo ErrHandle

   m_F101_DATE = P_F101_DATE
   mskDateF101.text = m_F101_DATE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_F101_DATE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_TOTAL_AMT(P_TOTAL_AMT As String)
On Error GoTo ErrHandle

   m_TOTAL_AMT = P_TOTAL_AMT
   txtAmt.text = Format_Money(m_TOTAL_AMT)

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_TOTAL_AMT")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_F101_ID(P_F101_ID As String)
   m_F101_ID = P_F101_ID
End Property

Public Property Let P_F101_TYPE(P_F101_TYPE As String)
   m_F101_TYPE = P_F101_TYPE
End Property

Public Property Let P_ORG_ID(P_ORG_ID As String)
On Error GoTo ErrHandle

   mClsOrg.ORG_ID = P_ORG_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_ORG_ID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_ORG_CODE(P_ORG_CODE As String)
On Error GoTo ErrHandle

   mskOrg.text = P_ORG_CODE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_ORG_CODE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_ORG_NAME(P_ORG_NAME As String)
On Error GoTo ErrHandle

   txtOrgName.text = P_ORG_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_ORG_NAME")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Private Function AskClearField() As Boolean
On Error GoTo ErrHandle

   If Not MsgBox("ข้อมูลรายละเอียดบัญชีจะถูกล้าง" & _
                  vbNewLine & _
                  "ต้องการแก้ไขปีงบประมาณหรือไม่", _
                  vbYesNo + vbQuestion + vbDefaultButton2, _
                  MSG_TITLE_QUESTION) = vbNo Then
      AskClearField = False
   Else
      AskClearField = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AskClearField")
   Err.Raise gErrhandler.LastErrNo, "AskClearField", gErrhandler.LastErrMsg
End Function

Private Sub onCboBudgetYearClick()
On Error GoTo ErrHandle

   If s_BUDGET_YEAR = cboBudgetYear.text Then GoTo BEFORE_EXIT

   If iMode = Add Or iMode = edit Or iMode = Initial Then
      If iMode = Add Or iMode = edit Then
         If AskClearField Then
            cboBudgetYear.listindex = indexCbo
            GoTo BEFORE_EXIT
         End If
      End If

      'Call ClearField
      Call ClearFieldList
      txtCreateDate.text = ""
      txtCreateUser.text = ""
      txtUpdateDate.text = ""
      txtUpdateUser.text = ""

      s_BUDGET_YEAR = cboBudgetYear.text
      indexCbo = cboBudgetYear.listindex
      Call defaultMoneyCode

      Call clsExp.init(mClsOrg.ORG_ID, cboBudgetYear.text, , CStr(IIf(mClsOrg.ORG_CENTER = FLAG_N, FLAG_Y, "")))
      Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
      Call clsExp.LoadData_ExpenseData(clsExpData)

      If mCArray.ItemCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If

      rowCount_Ins = 0
      grdData.Enabled = True
      Call calTotalAMT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "onCboBudgetYearClick")
   Err.Raise gErrhandler.LastErrNo, "onCboBudgetYearClick", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If bMachineDo Then GoTo BEFORE_EXIT

   Call onCboBudgetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If bMachineDo Then GoTo BEFORE_EXIT

   Call onCboBudgetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboName_Change()
On Error GoTo ErrHandle

   txtPosition.text = cboName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboName_Click()
On Error GoTo ErrHandle

   txtPosition.text = cboName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim frm As frmACCS522
Dim sOrgCode As String

   Set frm = New frmACCS522

   If Not cboBudgetYear.text = "" Then
      frm.BUDGET_YEAR = cboBudgetYear.text
      frm.Show vbModal

      If Not frm.SelectCancel Then
         txtAccCode.text = frm.gAcc_code
         txtAccName.text = frm.gAcc_name
         m_ACC_ID = frm.gAcc_id
         s_ACC_ID = m_ACC_ID

         If Not LoadGetExp(True) Then GoTo BEFORE_EXIT

         If txtBudgetType.text = CONST_BUDGET_TYPE_P Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_O Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_I Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_H Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_E Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
         End If

         mLock.UnlockUI
         If txtAmount.Enabled Then txtAmount.SetFocus
      End If
   Else
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, lblBudgetYear.Caption, "โปรดเลือก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   End If

   Unload frm
   Set frm = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddF101_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not CheckScreenPermission(gA1_FORM_F101_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
      GoTo BEFORE_EXIT
   End If

Dim frm As frmACCS103
Dim sOrgCode As String

   Set frm = New frmACCS103

   frm.ReserveForm = Me
   frm.FromReserve = True
   frm.P_ORG_CODE = mskOrg.text
   frm.P_ORG_ID = mClsOrg.ORG_ID
   frm.P_ORG_NAME = Trim$(txtOrgName.text)

   Call Openform_Child(frm, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddF101_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
'         grdData.Enabled = False

         txtAccCode.Enabled = False
         cmdAccount.Enabled = False
         txtAmount.Enabled = False
         txtRefData.Enabled = False

         If iMode = Add Or iMode = edit Then
            cmdAddList.Enabled = True
         Else
            cmdAddList.Enabled = False
         End If

         cmdEditList.Visible = True:  cmdEditList.Enabled = False
         cmdDelList.Visible = True: cmdDelList.Enabled = False

         cmdSaveList.Visible = False: cmdSaveList.Enabled = False
         cmdCancelList.Visible = False: cmdCancelList.Enabled = False

      Case Ready

         grdData.Enabled = True

         txtAccCode.Enabled = True
         cmdAccount.Enabled = True
         txtAmount.Enabled = True
         txtRefData.Enabled = True

         cmdAddList.Enabled = True
         cmdEditList.Visible = True:  cmdEditList.Enabled = True
         cmdDelList.Visible = True: cmdDelList.Enabled = True

         cmdSaveList.Visible = False: cmdSaveList.Enabled = False
         cmdCancelList.Visible = False: cmdCancelList.Enabled = False


      Case Add

         grdData.Enabled = False

         txtAccCode.Enabled = True
         cmdAccount.Enabled = True
         txtAmount.Enabled = True
         txtRefData.Enabled = True

         cmdAddList.Enabled = False
         cmdEditList.Visible = False: cmdEditList.Enabled = False
         cmdDelList.Visible = False: cmdDelList.Enabled = False

         cmdSaveList.Visible = True: cmdSaveList.Enabled = True
         cmdCancelList.Visible = True: cmdCancelList.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         cboBudgetYear.Enabled = False
         mskOrg.Enabled = False
         cmdFind.Enabled = False
         mskDate(0).Enabled = False

         txtPlan.Locked = True
         txtProject.Locked = True
         txtFundCode.Locked = True
         txtMoneyCode.Locked = True
         cboName.Enabled = False
         txtPosition.Locked = True
         mskDate(1).Enabled = False
         cmdCalen(1).Enabled = False

      Case Ready
         cboBudgetYear.Enabled = False
         mskOrg.Enabled = False
         cmdFind.Enabled = False
         mskDate(0).Enabled = False

         txtPlan.Locked = True
         txtProject.Locked = True
         txtFundCode.Locked = True
         txtMoneyCode.Locked = True
         cboName.Enabled = False
         txtPosition.Locked = True
         mskDate(1).Enabled = False
         cmdCalen(1).Enabled = False

      Case Add
         cboBudgetYear.Enabled = True

         If gUser.ORG_CENTER = "Y" Then
            mskOrg.Enabled = True
            cmdFind.Enabled = True
         End If

         mskDate(0).Enabled = True

         txtPlan.Locked = False
         txtProject.Locked = False
         txtFundCode.Locked = False
         txtMoneyCode.Locked = False
         cboName.Enabled = True
         txtPosition.Locked = False
         mskDate(1).Enabled = True
         cmdCalen(1).Enabled = True

         'ปิดหัว
         If mBlnDataFromOtherFrm Then
            Call EnableFormHeader
         End If
      Case edit
         cboBudgetYear.Enabled = False

         mskOrg.Enabled = False
         cmdFind.Enabled = False

         mskDate(0).Enabled = False

         txtPlan.Locked = False
         txtProject.Locked = False
         txtFundCode.Locked = False
         txtMoneyCode.Locked = False
         cboName.Enabled = True
         txtPosition.Locked = False
         mskDate(1).Enabled = True
         cmdCalen(1).Enabled = True

   End Select

   If (gUser.ORG_CENTER = "Y" And mClsOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mClsOrg.ORG_ID) Then
'      cmdDelete.Enabled = cBoolTag(cmdDelete.Tag)
'      cmdEdit.Enabled = cBoolTag(cmdEdit.Tag)
   Else
      cmdDelete.Enabled = False
      cmdEdit.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   iDMode = Add
   Call SetDetailMode(iDMode)
   Call ClearFieldList

   If txtAccCode.Visible And txtAccCode.Enabled Then
      txtAccCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, "กันเงินงบประมาณ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

   If Not DeleteData Then GoTo BEFORE_EXIT

   Call ClearField(, True)
   Call ClearFieldList

   Call SetHeaderEnabled(False)

   txtF101.text = ""
   mskDate(0).text = gConstMskDate

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call calTotalAMT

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

Private Sub cmdDelList_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการ รหัสบัญชี"), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   mCArray.Remove grdData.row
   mCGridEX.Rebind

   If grdData.Rowcount <= 0 Then
      iDMode = Initial
   Else
      iDMode = Ready
   End If

   Call SetDetailMode(iDMode)
   Call calTotalAMT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS104_1
   Set frm = New frmACCS104_1

   frm.P_F101_ID = m_F101_ID
   frm.P_SERVICE_OPTION = m_F101_TYPE

   frm.Show vbModal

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

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   grdRow = grdData.row
   m_ACC_ID = mCArray(grdData.row, COL.C_ACC_ID)

   If Not ValidateDetail(VALIDATE_UPDATE) Then GoTo BEFORE_EXIT
   If Not Edit_List Then GoTo BEFORE_EXIT

   grdData.row = grdRow
   Call calTotalAMT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT

   If iMode = edit Then
      If Not EditData Then GoTo BEFORE_EXIT
      iMode = Ready
   ElseIf iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      iMode = Ready
      mBlnDataFromOtherFrm = False
   End If

   iDMode = Initial

   Call SetHeaderEnabled(False)

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)

   Call LoadGetReserve
'   grdData.row = GrdRow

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

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateDetail(VALIDATE_INSERT) Then GoTo BEFORE_EXIT
   If Not Add_List Then GoTo BEFORE_EXIT

'   If grdData.ItemCount > 0 Then
'      iDMode = Ready
'   Else
'      iDMode = Initial
'   End If
'
'   Call SetDetailMode(iDMode)
'   grdData.row = grdData.Rowcount

   Call ClearFieldList

   If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
      mLock.UnlockUI
      txtAccCode.SetFocus
   End If

BEFORE_EXIT:
   Call calTotalAMT
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   If grdData.row = 0 Then GoTo BEFORE_EXIT

   txtAccCode.text = mCArray(grdData.row, COL.C_ACC_CODE)
   txtAccName.text = mCArray(grdData.row, COL.C_ACC_NAME)
   txtExpName.text = mCArray(grdData.row, COL.C_EXP_NAME)
   txtAmount.text = mCArray(grdData.row, COL.C_RESERVE_AMT)
   txtBudgetType.text = mCArray(grdData.row, COL.C_BUDGET_TYPE)
   txtBalance.text = mCArray(grdData.row, COL.C_AVAIBLE_AMOUNT)
   txtRefData.text = mCArray(grdData.row, COL.C_REMARK)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancelList_Click()
On Error GoTo ErrHandle

   If m_FLAG Then
      Call SetHeaderEnabled(False)
      mskDate(0).Enabled = True
      cmdCalen(0).Enabled = True
   End If

   If grdData.Rowcount <= 0 Then
      iDMode = Initial
   Else
      iDMode = Ready
   End If

   Call SetDetailMode(iDMode)
   Call ClearFieldList
   Call calTotalAMT
   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   cmdAddList.Enabled = False
   Call ClearField(, True)
   Call ClearFieldList

   txtF101.text = ""
   mskDate(0).text = gConstMskDate
   mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
   mClsOrg.ORG_ID = gUser.ORG_ID
   txtOrgName.text = gUser.Org_Name
   indexCbo = cboBudgetYear.listindex
   optRefDoc(0).value = True

   smode = "add"
   rowCount_Ins = 0
   cmdAddF101.tag = "1"

   Call SetHeaderEnabled(True)
   Call SetDetailEnabled(False)

   iMode = Add
   iDMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetListMode(iDMode)

   Call calTotalAMT

   If mskDate(0).Visible And mskDate(0).Enabled Then
      mskDate(0).SetFocus
   End If

   Call CheckRefDocOpt

   Call defaultMoneyCode

   If Not getFundCode Then
      GoTo BEFORE_EXIT
   End If

   If Not GetLastControlBudget Then
      GoTo BEFORE_EXIT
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

Private Sub defaultMoneyCode()
On Error GoTo ErrHandle

   If (Trim$(cboBudgetYear.text) <> "") And (Len(Trim$(cboBudgetYear.text)) = 4) Then
      txtMoneyCode.text = Mid$(Trim$(cboBudgetYear.text), 3, 2) & MONEY_CODE
   Else
      txtMoneyCode.text = Mid$(gUser.Default_Budget_Year, 3, 2) & MONEY_CODE
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "defaultMoneyCode")
   Err.Raise gErrhandler.LastErrNo, "defaultMoneyCode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   smode = "edit"
   iMode = edit
   Call SetHeaderEnabled(False)
   Call SetDetailEnabled(True)

   Call SetMode(Me, iMode)
   Call SetLocalMode(edit)
   Call SetListMode(Ready)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

   If smode = "add" Then
      mBlnDataFromOtherFrm = False

      iMode = Initial
      Call ClearField(, True)
      Call ClearFieldList
      Call SetMode(Me, iMode)
      Call SetLocalMode(Initial)
      txtF101.text = ""
      mskDate(0).text = gConstMskDate
      rowCount_Ins = 0

      m_FLAG = False
   ElseIf smode = "edit" Then
      iMode = Ready
      Call SetMode(Me, Ready)
      Call SetLocalMode(Ready)
      Call LoadGetReserve
   End If

   Call SetHeaderEnabled(False)
   Call SetDetailEnabled(False)
   Call SetListMode(Initial)
   Call calTotalAMT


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

   Call DoExit
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
Dim i As Long
Dim rcode As Long
Dim cls As clsPipeData
Dim sOrgCode As String

   If optRefDoc(1).value Then
      Dim frm As frmACCS103s
      Set frm = New frmACCS103s

      frm.g_Service_Option = "A"
      frm.g_FRM_FLAG = "104"
      frm.P_ORG_CODE = Trim$(mskOrg.text)
      frm.P_ORG_ID = mClsOrg.ORG_ID
      frm.P_ORG_NAME = txtOrgName.text

      Load frm
         frm.Show vbModal

         If Not frm.SelectCancel Then

            bMachineDo = True

            mskOrg.text = frm.P_104_ORG_CODE
            mClsOrg.ORG_ID = frm.P_104_ORG_ID
            txtOrgName.text = frm.P_104_ORG_NAME

            txtF101.text = frm.P_104_F101_NO

            m_F101_ID = frm.P_104_F101_ID
            m_F101_TYPE = frm.P_104_F101_TYPE
            mskDateF101.text = frm.P_104_F101_DATE
            txtAmt.text = frm.P_104_TOTAL_AMT
            txtReqNo.text = frm.P_104_REQ_NO

            If (m_F101_TYPE = gDOC_REQ_TYPE_E6 Or m_F101_TYPE = gDOC_REQ_TYPE_E10 Or m_F101_TYPE = gDOC_REQ_TYPE_E11) Then
               If frm.P_104_C_BUDGET_NAME <> "" Or frm.P_104_C_BUDGET_POS <> "" Or frm.P_104_C_BUDGET_DATE <> "" Then
                  cboName.text = frm.P_104_C_BUDGET_NAME
                  txtPosition.text = frm.P_104_C_BUDGET_POS
                  If frm.P_104_C_BUDGET_DATE <> "" Then
                     mskDate(1).text = frm.P_104_C_BUDGET_DATE
                  Else
                     mskDate(1).text = gConstMskDate
                  End If
               Else
                  Call GetLastControlBudget(True)
               End If
               cmdDetail.Visible = True
               cmdDetail.Enabled = True
            Else
               Call GetLastControlBudget(True)
               mskDate(1).text = gConstMskDate
               cmdDetail.Visible = False
               cmdDetail.Enabled = False
            End If

            bMachineDo = False

         End If

         Unload frm
   ElseIf optRefDoc(0).value Then
      Dim frm141 As frmACCS141
      Set frm141 = New frmACCS141

      If gUser.ORG_CENTER <> "Y" Then
         frm141.P_LOCK_ORG = True
      End If

      If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, , mClsOrg, IIf(gUser.IsOrgCenter, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then
         mLock.UnlockUI
         If mskOrg.Visible And mskOrg.Enabled Then
            mskOrg.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      frm141.P_ORG_CODE = mskOrg.text
      frm141.P_RESERVE_FLAG = "R"
      frm141.Show vbModal

      If frm141.P_SELECTED Then
         mskOrg.text = frm141.P_ORG_CODE
         If Not GetOrg_Acc(mClsOrg, mskOrg, IIf(gUser.ORG_CENTER = FLAG_Y, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then GoTo BEFORE_EXIT
         txtOrgName.text = mClsOrg.Org_Name

         bMachineDo = True

         txtF101.text = frm141.P_DOC_NO

         s_PV_NO = frm141.P_DOC_NO
         s_PV_DATE = frm141.P_DOC_DATE
         s_PV_ID = frm141.P_DOC_ID
         s_PV_TYPE = frm141.P_PV_TYPE
         m_F101_TYPE = frm141.P_DOC_REQ_TYPE
         mskDateF101.text = ThaiDate(frm141.P_DOC_DATE)
         txtAmt.text = Format_Number(frm141.P_DOC_AMT, , , True)
         txtReqNo.text = ""

         Call GetLastControlBudget(True)
         mskDate(1).text = gConstMskDate
         cmdDetail.Visible = False
         cmdDetail.Enabled = False

         bMachineDo = False

      End If
      Unload frm141
   End If

   Set frm = Nothing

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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim oldOrgId As String
   Dim blnOrgNotChange As Boolean

   oldOrgId = mskOrg.tag
   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, IIf(gUser.ORG_CENTER = FLAG_Y, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG))
   blnOrgNotChange = (oldOrgId = mClsOrg.ORG_ID)
   If mClsOrg.ORG_CENTER = "Y" Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mClsOrg.ORG_ID, , blnOrgNotChange)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID, , blnOrgNotChange)
   End If

   s_BUDGET_YEAR = cboBudgetYear.text
   Call defaultMoneyCode
   If Not getFundCode Then
      GoTo BEFORE_EXIT
   End If
   If Not GetLastControlBudget((Not blnOrgNotChange)) Then
      GoTo BEFORE_EXIT
   End If

   mLock.UnlockUI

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

Private Function Add_List() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   Add_List = False
   ReDim pData(COL.C_COUNT) As String

   pData(COL.C_ACC_CODE) = Trim$(txtAccCode.text)
   pData(COL.C_ACC_NAME) = Trim$(txtAccName.text)
   pData(COL.C_EXP_NAME) = Trim$(txtExpName.text)
   pData(COL.C_BUDGET_TYPE) = Trim$(txtBudgetType.text)
   pData(COL.C_RESERVE_AMT) = Trim$(txtAmount.text)
   pData(COL.C_RESERVE_D_ID) = mCArray(grdData.row, COL.C_RESERVE_D_ID)
   pData(COL.C_AVAIBLE_AMOUNT) = Trim$(txtBalance.text)
   pData(COL.C_REMARK) = Trim$(txtRefData.text)
   pData(COL.C_ACC_ID) = s_ACC_ID
   pData(COL.C_EXP_ID) = s_EXP_ID
   pData(COL.C_EXP_D_ID) = s_EXP_D_ID

   mCArray.Add pData
   mCGridEX.Rebind
   Add_List = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_List")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Edit_List() As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim i As Long
Dim cls As clsPipeData
   Edit_List = False

   mCArray(grdData.row, COL.C_ACC_ID) = s_ACC_ID
   mCArray(grdData.row, COL.C_ACC_CODE) = Trim$(txtAccCode.text)
   mCArray(grdData.row, COL.C_ACC_NAME) = Trim$(txtAccName.text)
   mCArray(grdData.row, COL.C_EXP_NAME) = Trim$(txtExpName.text)
   mCArray(grdData.row, COL.C_RESERVE_AMT) = Trim$(txtAmount.text)
   mCArray(grdData.row, COL.C_BUDGET_TYPE) = Trim$(txtBudgetType.text)
   mCArray(grdData.row, COL.C_AVAIBLE_AMOUNT) = Trim$(txtBalance.text)
   mCArray(grdData.row, COL.C_REMARK) = Trim$(txtRefData.text)

   mCArray(grdData.row, COL.C_ACC_ID) = s_ACC_ID
   mCArray(grdData.row, COL.C_EXP_ID) = s_EXP_ID
   mCArray(grdData.row, COL.C_EXP_D_ID) = s_EXP_D_ID

   mCGridEX.Rebind

   Edit_List = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Edit_List")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function LoadGetReserve() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim useFlag As String
bMachineDo = True

   LoadGetReserve = False
   Call clsExp.init(mClsOrg.ORG_ID, cboBudgetYear.text, , CStr(IIf(mClsOrg.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
   Call clsExp.LoadData_ExpenseData(clsExpData)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_ID", s_RESERVE_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_GetReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, "DETIAL_COUNT"))

   s_RESERVE_ID = SASDGetValue(gSaSc, rcode, "RESERVE_ID")
   s_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   mClsOrg.ORG_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   s_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   s_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   s_RESERVE_DATE = SASDGetValue(gSaSc, rcode, "RESERVE_DATE")
   m_F101_TYPE = SASDGetValue(gSaSc, rcode, "DOC_REQ_TYPE")
   s_F101_ID = SASDGetValue(gSaSc, rcode, "F101_ID")
   s_E6_F101_ID = SASDGetValue(gSaSc, rcode, "E6_F101_ID")
   s_E10_F101_ID = SASDGetValue(gSaSc, rcode, "E10_F101_ID")
   s_E11_F101_ID = SASDGetValue(gSaSc, rcode, "E11_F101_ID")
   s_TOTAL_AMT = SASDGetValue(gSaSc, rcode, "TOTAL_AMT")
   s_DOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   s_CREATE_USER = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   s_CREATE_DATETIME = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   s_UPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   s_UPDATE_DATETIME = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   s_F101_NO = SASDGetValue(gSaSc, rcode, "F101_NO")
   s_F101_DATE = SASDGetValue(gSaSc, rcode, "F101_DATE")
   s_REQUEST_NO = SASDGetValue(gSaSc, rcode, "REQUEST_NO")
   s_F101_AMT = SASDGetValue(gSaSc, rcode, "F101_AMT")
   s_REF_TYPE = SASDGetValue(gSaSc, rcode, "REF_TYPE")
   s_PV_ID = SASDGetValue(gSaSc, rcode, "PV_ID")
   s_PV_NO = SASDGetValue(gSaSc, rcode, "PV_NO")
   s_PV_DATE = SASDGetValue(gSaSc, rcode, "PV_DATE")
   s_PV_TYPE = SASDGetValue(gSaSc, rcode, "PV_TYPE")
   txtPlan.text = SASDGetValue(gSaSc, rcode, "PLAN_CODE")
   txtProject.text = SASDGetValue(gSaSc, rcode, "PROJECT_CODE")
   txtFundCode.text = SASDGetValue(gSaSc, rcode, "FUND_CODE")
   txtMoneyCode.text = SASDGetValue(gSaSc, rcode, "MONEY_CODE")
   cboName.text = SASDGetValue(gSaSc, rcode, "CONTROL_BUDGET_NAME")
   txtPosition.text = SASDGetValue(gSaSc, rcode, "CONTROL_BUDGET_POS")
   useFlag = SASDGetValue(gSaSc, rcode, "USE_FLAG")
   If useFlag = "Y" Then
      lblUseFlag.Caption = DEBIT_DESC
   Else
      lblUseFlag.Caption = ""
   End If

   If SASDGetValue(gSaSc, rcode, "CONTROL_BUDGET_DATE") <> "" Then
      mskDate(1).text = ThaiDate(SASDGetValue(gSaSc, rcode, "CONTROL_BUDGET_DATE"))
   Else
      mskDate(1).text = gConstMskDate
   End If

   If s_F101_ID <> "" Then
      m_F101_ID = s_F101_ID
   ElseIf s_E6_F101_ID <> "" Then
      m_F101_ID = s_E6_F101_ID
   ElseIf s_E10_F101_ID <> "" Then
      m_F101_ID = s_E10_F101_ID
   ElseIf s_E11_F101_ID <> "" Then
      m_F101_ID = s_E11_F101_ID
   Else
      m_F101_ID = ""
   End If

   mskOrg.text = Format_OrgAddress(s_ORG_FULLCODE)
   If Not GetOrg_Acc(mClsOrg, mskOrg, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = s_ORG_NAME
   mskDate(0).text = ThaiDate(s_RESERVE_DATE)

   If s_REF_TYPE = "1" Then
      optRefDoc(0).value = True
   ElseIf s_REF_TYPE = "2" Then
      optRefDoc(1).value = True
   End If

   Call CheckRefDocOpt

   bMachineDo = True
   If s_REF_TYPE = "1" Then
      txtF101.text = s_PV_NO
      mskDateF101.text = ThaiDate(s_PV_DATE)
   ElseIf s_REF_TYPE = "2" Then
      txtF101.text = s_F101_NO
      mskDateF101.text = ThaiDate(s_F101_DATE)
   End If
   bMachineDo = False

   txtTotalAmt.text = Format_Money(s_TOTAL_AMT)
   txtCreateUser.text = s_CREATE_USER
   txtCreateDate.text = ThaiDate(s_CREATE_DATETIME)
   txtUpdateUser.text = s_UPDATE_USER
   txtUpdateDate.text = ThaiDate(s_UPDATE_DATETIME)
   txtAmt.text = Format_Money(s_F101_AMT)
   txtReqNo.text = s_REQUEST_NO

   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL.C_RESERVE_AMT, "RESERVE_AMT")
   Call cls.SetValue(COL.C_RESERVE_D_ID, "RESERVE_D_ID")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL.C_EXP_D_ID, "EXP_D_ID")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_REMARK, "REMARK")

   mCArray.Clear
   ReDim pData(COL.C_COUNT) As String

   For i = 0 To Rowcount - 1
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)

      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      If pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
         ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
         ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
         ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
         ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
      End If

      If pData(COL.C_EXP_NAME) <> "" Then
         cboExpItem.text = pData(COL.C_EXP_NAME)
         pData(COL.C_AVAIBLE_AMOUNT) = Format_Number(clsExp.EXP_AVAIL_AMT(cboExpItem.value))
      End If

      pData(COL.C_RESERVE_D_ID) = cls.GetValue(COL.C_RESERVE_D_ID)
      pData(COL.C_RESERVE_AMT) = Format_Money(cls.GetValue(COL.C_RESERVE_AMT))
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)

      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_EXP_ID) = cls.GetValue(COL.C_EXP_ID)
      pData(COL.C_EXP_D_ID) = cls.GetValue(COL.C_EXP_D_ID)
      mCArray.Add pData
   Next i

   txtAccCode.text = mCArray(1, COL.C_ACC_CODE)
   txtAccName.text = mCArray(1, COL.C_ACC_NAME)
   txtExpName.text = mCArray(1, COL.C_EXP_NAME)
   txtAmount.text = mCArray(1, COL.C_RESERVE_AMT)
   txtBalance.text = mCArray(1, COL.C_AVAIBLE_AMOUNT)
   txtBudgetType.text = mCArray(1, COL.C_BUDGET_TYPE)
   txtRefData.text = mCArray(1, COL.C_REMARK)

   mCGridEX.Rebind

bMachineDo = False

   LoadGetReserve = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadGetExp(Optional bShowLookup As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

Dim sExpID As String

Dim frm As frmACCS184
Dim lngSelectedRow As Long

   LoadGetExp = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTIONS", "B") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", m_ACC_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_FLAG", CStr(IIf(mClsOrg.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EXP_ID", sExpID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstExpenseMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   If mExpSelectedRow = 0 Then
      lngSelectedRow = 1
   Else
      lngSelectedRow = mExpSelectedRow
   End If

   If bShowLookup Or (Trim$(s_EXP_D_ID) = "") Then
      If Rowcount > 1 Then
         Set frm = New frmACCS184
         Load frm

            frm.init (rcode)
            frm.Show vbModal

            If Not frm.P_SELECTED Then GoTo BEFORE_EXIT

            lngSelectedRow = frm.P_SELECTED_ROW
            mExpSelectedRow = lngSelectedRow

         Unload frm
      Else
         lngSelectedRow = Rowcount
         mExpSelectedRow = lngSelectedRow
      End If
   End If

   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL_EXP.C_COUNT, rcode)
   Call cls.SetValue(COL_EXP.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL_EXP.C_AVI_MONEY, "AVAILABLE_BALANCE")
   Call cls.SetValue(COL_EXP.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL_EXP.C_EXP_D_ID, "EXP_D_ID")
   Call cls.SetValue(COL_EXP.C_BUDGET_TYPE, "BUDGET_TYPE")
   If bShowLookup Or mExpSelectedRow > 0 Then
      For i = 0 To lngSelectedRow - 1
         s_BALANCE = Format_Money(cls.GetValue(COL_EXP.C_AVI_MONEY))
         txtExpName.text = cls.GetValue(COL_EXP.C_EXP_NAME)
         txtBalance.text = s_BALANCE
         txtBudgetType.text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
         s_EXP_ID = cls.GetValue(COL_EXP.C_EXP_ID)
         s_EXP_D_ID = cls.GetValue(COL_EXP.C_EXP_D_ID)
         txtExpName.id = s_EXP_ID
      Next i
   Else
      If Rowcount > 1 Then
         For i = 0 To Rowcount
            s_BALANCE = Format_Money(cls.GetValue(COL_EXP.C_AVI_MONEY))
            txtExpName.text = cls.GetValue(COL_EXP.C_EXP_NAME)
            txtBalance.text = s_BALANCE
            txtBudgetType.text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
            s_EXP_ID = cls.GetValue(COL_EXP.C_EXP_ID)
            s_EXP_D_ID = cls.GetValue(COL_EXP.C_EXP_D_ID)
            txtExpName.id = s_EXP_ID
            If s_EXP_D_ID = mCArray(grdData.row, COL.C_EXP_D_ID) Then Exit For
         Next i
      Else
            s_BALANCE = Format_Money(cls.GetValue(COL_EXP.C_AVI_MONEY))
            txtExpName.text = cls.GetValue(COL_EXP.C_EXP_NAME)
            txtBalance.text = s_BALANCE
            txtBudgetType.text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
            s_EXP_ID = cls.GetValue(COL_EXP.C_EXP_ID)
            s_EXP_D_ID = cls.GetValue(COL_EXP.C_EXP_D_ID)
            txtExpName.id = s_EXP_ID
      End If
   End If
   s_UPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   s_UPDATE_DATETIME = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")

   LoadGetExp = True

BEFORE_EXIT:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetExp")
   Err.Raise gErrhandler.LastErrNo, "LoadGetExp", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim in_ACC_ID As String
Dim in_EXP_ID As String
Dim in_DEBIT_AMT As String
Dim in_EXP_D_ID As String
Dim in_BUDGET_YEAR As String
Dim in_REF_TYPE As String
Dim in_PLAN_CODE As String
Dim in_PROJECT_CODE As String
Dim in_FUND_CODE As String
Dim in_MONEY_CODE As String
Dim in_CONTROL_BUDGET_NAME As String
Dim in_CONTROL_BUDGET_POS As String
Dim in_CONTROL_BUDGET_DATE As String
Dim in_REMARK As String

   InsertData = False

   pSASD = gSaSc.SASDAlloc

   If optRefDoc(0).value Then
      in_REF_TYPE = "1"
   ElseIf optRefDoc(1).value Then
      in_REF_TYPE = "2"
   End If

   in_PLAN_CODE = Trim$(txtPlan.text)
   in_PROJECT_CODE = Trim$(txtProject.text)
   in_FUND_CODE = Trim$(txtFundCode.text)
   in_MONEY_CODE = Trim$(txtMoneyCode.text)
   in_CONTROL_BUDGET_NAME = Trim$(cboName.text)
   in_CONTROL_BUDGET_POS = Trim$(txtPosition.text)
   in_CONTROL_BUDGET_DATE = DateDMY2YMD(mskDate(1).text)

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_DATE", DateDMY2YMD(mskDate(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdData.Rowcount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtTotalAmt.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PLAN_CODE", in_PLAN_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PROJECT_CODE", in_PROJECT_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FUND_CODE", in_FUND_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_CODE", in_MONEY_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CONTROL_BUDGET_NAME", in_CONTROL_BUDGET_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CONTROL_BUDGET_POS", in_CONTROL_BUDGET_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CONTROL_BUDGET_DATE", in_CONTROL_BUDGET_DATE) Then GoTo BEFORE_EXIT

   If m_F101_TYPE = gDOC_REQ_TYPE_A1 Then
      If Not SASDAddVar(gSaSc, pSASD, "F101_ID", m_F101_ID) Then GoTo BEFORE_EXIT
   ElseIf m_F101_TYPE = gDOC_REQ_TYPE_E6 Then
      If Not SASDAddVar(gSaSc, pSASD, "E6_F101_ID", m_F101_ID) Then GoTo BEFORE_EXIT
   ElseIf m_F101_TYPE = gDOC_REQ_TYPE_E10 Then
      If Not SASDAddVar(gSaSc, pSASD, "E10_F101_ID", m_F101_ID) Then GoTo BEFORE_EXIT
   ElseIf m_F101_TYPE = gDOC_REQ_TYPE_E11 Then
      If Not SASDAddVar(gSaSc, pSASD, "E11_F101_ID", m_F101_ID) Then GoTo BEFORE_EXIT
   ElseIf m_F101_TYPE = gDOC_REQ_TYPE_PV Then
      If Not SASDAddVar(gSaSc, pSASD, "PV_ID", s_PV_ID) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "DOC_REQ_TYPE", m_F101_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_TYPE", in_REF_TYPE) Then GoTo BEFORE_EXIT

   For i = 0 To grdData.Rowcount - 1
      in_ACC_ID = mCArray(i + 1, COL.C_ACC_ID)
      in_EXP_ID = mCArray(i + 1, COL.C_EXP_ID)
      in_DEBIT_AMT = UnFormat_Number(mCArray(i + 1, COL.C_RESERVE_AMT))
      in_EXP_D_ID = mCArray(i + 1, COL.C_EXP_D_ID)
      in_BUDGET_YEAR = cboBudgetYear.text
      in_REMARK = mCArray(i + 1, COL.C_REMARK)

      If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", in_ACC_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", in_EXP_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RESERVE_AMT", in_DEBIT_AMT, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_D_ID", in_EXP_D_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", in_REMARK, i) Then GoTo BEFORE_EXIT
   Next i

   If Not modUtil.CallService(gSaSc, "A1_InsReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   s_RESERVE_ID = SASDGetValue(gSaSc, rcode, "RESERVE_ID")
   txtCreateUser.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_USER"))
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_USER"))
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))

   frm102_update = True
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim in_ACC_ID As String
Dim in_EXP_ID As String
Dim in_DEBIT_AMT As String
Dim in_EXP_D_ID As String
Dim in_BUDGET_YEAR As String
Dim in_PLAN_CODE As String
Dim in_PROJECT_CODE As String
Dim in_FUND_CODE As String
Dim in_MONEY_CODE As String
Dim in_CONTROL_BUDGET_NAME As String
Dim in_CONTROL_BUDGET_POS As String
Dim in_CONTROL_BUDGET_DATE As String
Dim in_REMARK As String

   EditData = False

   in_PLAN_CODE = Trim$(txtPlan.text)
   in_PROJECT_CODE = Trim$(txtProject.text)
   in_FUND_CODE = Trim$(txtFundCode.text)
   in_MONEY_CODE = Trim$(txtMoneyCode.text)
   in_CONTROL_BUDGET_NAME = Trim$(cboName.text)
   in_CONTROL_BUDGET_POS = Trim$(txtPosition.text)
   in_CONTROL_BUDGET_DATE = DateDMY2YMD(mskDate(1).text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_ID", s_RESERVE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PLAN_CODE", in_PLAN_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PROJECT_CODE", in_PROJECT_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FUND_CODE", in_FUND_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_CODE", in_MONEY_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CONTROL_BUDGET_NAME", in_CONTROL_BUDGET_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CONTROL_BUDGET_POS", in_CONTROL_BUDGET_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CONTROL_BUDGET_DATE", in_CONTROL_BUDGET_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdData.Rowcount) Then GoTo BEFORE_EXIT
   For i = 0 To grdData.Rowcount - 1
      in_ACC_ID = mCArray(i + 1, COL.C_ACC_ID)
      in_EXP_ID = mCArray(i + 1, COL.C_EXP_ID)
      in_DEBIT_AMT = UnFormat_Number(mCArray(i + 1, COL.C_RESERVE_AMT))
      in_EXP_D_ID = mCArray(i + 1, COL.C_EXP_D_ID)
      in_BUDGET_YEAR = cboBudgetYear.text
      in_REMARK = mCArray(i + 1, COL.C_REMARK)

      If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", in_ACC_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", in_EXP_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DEBIT_AMT", in_DEBIT_AMT, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_D_ID", in_EXP_D_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", in_REMARK, i) Then GoTo BEFORE_EXIT
   Next i

   If Not modUtil.CallService(gSaSc, "A1_UpdReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   EditData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim cls As clsPipeData
   DeleteData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_ID", s_RESERVE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_DelReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function LoadACC() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pData() As String
Dim Rowcount As Long
Dim i As Long
Dim cls As clsPipeData

Dim frm As frmACCS184
Dim lngSelectedRow As Long

   LoadACC = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE", Trim$(txtAccCode.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstAccountLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสบัญชี") Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL_ACC.C_COUNT, rcode)
   Call cls.SetValue(COL_ACC.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL_ACC.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL_ACC.C_ACC_NAME, "ACC_NAME")

   txtAccCode.text = cls.GetValue(COL_ACC.C_ACC_CODE)
   m_ACC_ID = cls.GetValue(COL_ACC.C_ACC_ID)
   txtAccName.text = cls.GetValue(COL_ACC.C_ACC_NAME)
   s_ACC_ID = m_ACC_ID

   LoadACC = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadACC")
   Err.Raise gErrhandler.LastErrNo, "LoadACC", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS104s
Dim sOrgCode As String
Dim i As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCS104s

   frm.g_Org_ID = gUser.ORG_ID
   Load frm

   frm.Show vbModal
   If Not frm.SelectCancel Then

      s_RESERVE_ID = frm.g_RESERVE_ID
      mClsOrg.ORG_ID = frm.s_Org_ID
      mClsOrg.ORG_CENTER = frm.s_Org_Center
      s_BUDGET_YEAR = frm.g_budget_year
      cboBudgetYear.text = s_BUDGET_YEAR
      cboBudgetYear.listindex = GetListIndexByText(cboBudgetYear)

      Call clsExp.init(mClsOrg.ORG_ID, cboBudgetYear.text, , CStr(IIf(mClsOrg.ORG_CENTER = FLAG_N, FLAG_Y, "")))
      Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
      Call clsExp.LoadData_ExpenseData(clsExpData)
      Call LoadGetReserve

      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)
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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set clsExp = New clsExpense
   Set clsExpData = New clsExpenseData

   Me.tag = SCREEN_ID

   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdSave.tag = SERVICE_CODE_SAVE

   cmdAddF101.tag = "1"

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty

   mClsOrg.ORG_ID = gUser.ORG_ID
   mClsOrg.ORG_CENTER = gUser.ORG_CENTER

   If m_FLAG Then
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetListMode(Ready)
      Call SetHeaderEnabled(False)

      Call defaultMoneyCode
      Call getFundCode
      Call GetLastControlBudget
   Else
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetListMode(Initial)
'      Call setHeaderEnabled(True)
   End If

   If mClsOrg.ORG_CENTER = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mClsOrg.ORG_ID) Then
         cmdAdd.Visible = False
         cmdSearch.Visible = False
      Else
         Call clsExp.init(mClsOrg.ORG_ID, cboBudgetYear.text)
         Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
         Call clsExp.LoadData_ExpenseData(clsExpData)
      End If
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID) Then
         cmdAdd.Visible = False
         cmdSearch.Visible = False
      Else
         Call clsExp.init(mClsOrg.ORG_ID, cboBudgetYear.text, , FLAG_Y)
         Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
         Call clsExp.LoadData_ExpenseData(clsExpData)
      End If
   End If

   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(0).Visible = True
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Visible = True

   mskOrg.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name

   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If

   optRefDoc(0).value = True
   s_BUDGET_YEAR = cboBudgetYear.text
   cmdFind.Enabled = False
   mskOrg.Enabled = False
   txtOrgName.Enabled = False

   Call SetHeaderEnabled(False)
   Call SetDetailEnabled(False)

   frm102_update = False
   Call CheckRefDocOpt
   Call SetSmartTab

   cboName.Clone = gCboOfficer
   cboName.LockLevel = cbsOffice

   Call SetLocalMode(Initial)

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

Private Sub SetSmartTab()
On Error GoTo ErrHandle

   SmtTab.AddMenu MENU_NAME_1
   SmtTab.AddMenu MENU_NAME_2
   SmtTab.ShowMenu
   SmtTab.Selected(0) = True
   fraDetail(0).Visible = True
   fraDetail(1).Visible = False
   SmtTab.Left = 90
   SmtTab.Top = 1740

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSmartTab")
   Err.Raise gErrhandler.LastErrNo, "SetSmartTab", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", 27, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 26, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบประมาณ", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 17, jgexAlignRight)
   m_TotalWidth = 100
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS104 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub calTotalAMT()
Dim i As Long
Dim tempAmount As Double

   For i = 0 To grdData.Rowcount - 1
      'txtTotalAmt.text = Format_Number(val(UnFormat_Number(mCArray(i + 1, COL.C_RESERVE_AMT))) + val(UnFormat_Number(txtTotalAmt.text)))

      tempAmount = tempAmount + val(UnFormat_Number(mCArray(i + 1, COL.C_RESERVE_AMT)))
   Next i

   If tempAmount > 0 Then
      txtTotalAmt.text = Format_Number(tempAmount)
   Else
      txtTotalAmt.text = ""
   End If

End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
Dim i As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtAccCode.text = mCArray(grdData.row, COL.C_ACC_CODE)
   txtAccName.text = mCArray(grdData.row, COL.C_ACC_NAME)
   txtExpName.text = mCArray(grdData.row, COL.C_EXP_NAME)
   txtAmount.text = mCArray(grdData.row, COL.C_RESERVE_AMT)
   txtBudgetType.text = mCArray(grdData.row, COL.C_BUDGET_TYPE)
   txtBalance.text = mCArray(grdData.row, COL.C_AVAIBLE_AMOUNT)
   txtRefData.text = mCArray(grdData.row, COL.C_REMARK)

   s_EXP_D_ID = mCArray(grdData.row, COL.C_EXP_D_ID)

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

Private Sub SetHeaderEnabled(pData As Boolean)
On Error GoTo ErrHandle

   cmdAddF101.Enabled = pData And GetCondition(cmdAddF101.tag, "1", "0", True, False)
   cmdCalen(0).Enabled = pData
   cmdF101.Enabled = pData
   cboBudgetYear.Enabled = pData
   mskDate(0).Enabled = pData
   optRefDoc(0).Enabled = pData
   optRefDoc(1).Enabled = pData

   If txtF101.text = "" Then
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
   ElseIf (m_F101_TYPE = gDOC_REQ_TYPE_E6 Or m_F101_TYPE = gDOC_REQ_TYPE_E10 Or m_F101_TYPE = gDOC_REQ_TYPE_E11) Then
      cmdDetail.Visible = True
      cmdDetail.Enabled = True
   Else
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
   End If

   If gUser.ORG_CENTER = "Y" Then
      cmdFind.Enabled = pData
      mskOrg.Enabled = pData
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setHeaderEnabled")
   Err.Raise gErrhandler.LastErrNo, "setHeaderEnabled", gErrhandler.LastErrMsg
End Sub

Public Function GetF101() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String
Dim sF101ReqDocNo As String
Dim sReserveData As String
Dim strTmpDate As String
Dim strCBudgetName As String
Dim strCBudgetPos As String
Dim strCBudgetDate As String
Dim strF101BudgetYear As String
Dim lngReserveData As Long
Dim blnMDoTmp As Boolean

GetF101 = False

   sServiceName = "A1_LstForReserveMoney"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not mClsOrg Is Nothing Then
      If mClsOrg.ORG_ID <> "" Then
         If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F101_NO", m_F101_NO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   sReserveData = SASDGetValue_Array(gSaSc, lngSout, "RESERVE_REC", 0)
   lngReserveData = 1

   m_F101_ID = GetParam(sReserveData, lngReserveData, False)
   m_F101_TYPE = GetParam(sReserveData, lngReserveData, False)
   txtF101.text = GetParam(sReserveData, lngReserveData, False)
   strTmpDate = ThaiDate(GetParam(sReserveData, lngReserveData, False))
   If strTmpDate <> "" Then
      mskDateF101.text = strTmpDate
   Else
      mskDateF101.text = gConstMskDate
   End If

   Call GetParam(sReserveData, lngReserveData, False) ' REQ_TYPE
   Call GetParam(sReserveData, lngReserveData, False) ' PROCURE_METHOD

   txtAmt.text = Format_Number(GetParam(sReserveData, lngReserveData, False))

   strCBudgetName = GetParam(sReserveData, lngReserveData, False)
   strCBudgetPos = GetParam(sReserveData, lngReserveData, False)
   strCBudgetDate = ThaiDate(GetParam(sReserveData, lngReserveData, False))

   If (m_F101_TYPE = gDOC_REQ_TYPE_E6 Or m_F101_TYPE = gDOC_REQ_TYPE_E10 Or m_F101_TYPE = gDOC_REQ_TYPE_E11) Then
      If strCBudgetName <> "" Or strCBudgetPos <> "" Or strCBudgetDate <> "" Then
         cboName.text = strCBudgetName
         txtPosition.text = strCBudgetPos
         If strCBudgetDate <> "" Then
            mskDate(1).text = strCBudgetDate
         Else
            mskDate(1).text = gConstMskDate
         End If
      Else
         Call GetLastControlBudget(True)
      End If
   Else
      Call GetLastControlBudget(True)
      mskDate(1).text = gConstMskDate
   End If

   strF101BudgetYear = GetParam(sReserveData, lngReserveData, False)

   blnMDoTmp = bMachineDo
   bMachineDo = True
   cboBudgetYear.listindex = FindComboIndexByValue(cboBudgetYear, strF101BudgetYear, 0)
   bMachineDo = blnMDoTmp

   If cboBudgetYear.ListCount = 0 Then
        iMode = Initial
        iDMode = Initial
        Call SetMode(Me, iMode)
        Call SetLocalMode(Initial)
        Call SetDetailMode(iDMode)
        cmdAdd.Visible = False
        cmdSearch.Visible = False
        cmdDetail.Enabled = False
        cmdCalen(0).Enabled = False
   End If

   Call clsExp.init(mClsOrg.ORG_ID, cboBudgetYear.text, , CStr(IIf(mClsOrg.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
   Call clsExp.LoadData_ExpenseData(clsExpData)

   sF101ReqDocNo = SASDGetValue_Array(gSaSc, lngSout, "REQUEST_NO", 0)
   sF101ReqDocNo = Replace(Mid$(sF101ReqDocNo, 1, Len(sF101ReqDocNo) - 1), "|", ", ")

   txtReqNo.text = sF101ReqDocNo

GetF101 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(cboBudgetYear, i)
   Call SetCtrlProperty(mskOrg, i)
   Call SetCtrlProperty(cmdFind, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)

   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdCalen(0), i)
   Call SetCtrlProperty(optRefDoc(0), i)
   Call SetCtrlProperty(optRefDoc(1), i)

   Call SetSmartTextBoxProperty(txtF101, i, True)
   Call SetCtrlProperty(cmdF101, i)
   Call SetSmartTextBoxProperty(mskDateF101, i, True, , , Align_Center)

   Call SetCtrlProperty(cmdAddF101, i)

   Call SetSmartTextBoxProperty(txtReqNo, i, True)
   Call SetCtrlProperty(cmdDetail, i)
   Call SetCtrlProperty(SmtTab, i)

   Call SetSmartTextBoxProperty(txtAmt, i, True)

   Call SetCtrlProperty(grdData, i)

   Call SetSmartTextBoxProperty(txtTotalAmt, i, True)

   Call SetSmartTextBoxProperty(txtAccCode, i, , , gMaxLengthAccCode, Align_Center)
   Call SetCtrlProperty(cmdAccount, i)
   Call SetSmartTextBoxProperty(txtAccName, i, True)

   Call SetSmartTextBoxProperty(txtExpName, i, True)
   Call SetSmartTextBoxProperty(txtBudgetType, i, True)
   Call SetSmartTextBoxProperty(txtBalance, i, True)

   Call SetSmartTextBoxProperty(txtAmount, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtRefData, i)

   Call SetCtrlProperty(cmdAddList, i)
   Call SetCtrlProperty(cmdEditList, i)
   Call SetCtrlProperty(cmdDelList, i)

   Call SetCtrlProperty(cmdSaveList, i)
   Call SetCtrlProperty(cmdCancelList, i)

   Call SetSmartTextBoxProperty(txtPlan, i, , eNormal, 5, Align_Left)
   Call SetSmartTextBoxProperty(txtProject, i, , eNormal, 5, Align_Left)
   Call SetSmartTextBoxProperty(txtFundCode, i, , eNormal, 10, Align_Left)
   Call SetSmartTextBoxProperty(txtMoneyCode, i, , eNormal, 7, Align_Left)
   Call SetCtrlProperty(cboName, i)
   Call SetSmartTextBoxProperty(txtPosition, i, , eNormal, 100, Align_Left)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdCalen(1), i)

   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)

   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)

   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailEnabled(pData As Boolean)
On Error GoTo ErrHandle

   cmdAccount.Enabled = pData
   cmdAccount.TabStop = pData

   txtAccCode.Enabled = pData
   txtAccCode.TabStop = pData

   txtAmount.Enabled = pData
   txtAmount.TabStop = pData

   txtRefData.Enabled = pData
   txtRefData.TabStop = pData

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailEnabled")
   Err.Raise gErrhandler.LastErrNo, "SetDetailEnabled", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional bOrgChange As Boolean = False, Optional ByVal DefaultUserOrg As Boolean = False)
On Error GoTo ErrHandle

   mskDate(0).text = gConstMskDate
   txtF101.text = ""
   m_F101_ID = ""
   m_F101_TYPE = ""
   s_PV_TYPE = ""

   txtAmt.text = ""
   txtReqNo.text = ""
   mskDateF101.text = ""
   txtCreateDate.text = ""
   txtCreateUser.text = ""
   txtUpdateDate.text = ""
   txtUpdateUser.text = ""

   lblUseFlag.Caption = ""

   If iMode <> Add Then
      txtPlan.text = ""
      txtProject.text = ""
      txtFundCode.text = ""
      cboName.text = ""
      txtPosition.text = ""
      mskDate(1).text = gConstMskDate
      If Not bOrgChange Then
         txtPlan.text = ""
         txtProject.text = ""
         txtMoneyCode.text = ""
         cboName.text = ""
         txtPosition.text = ""
         mskDate(1).text = gConstMskDate
      End If
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind

      Call calTotalAMT
      Call SetDetailMode(Initial)
   End If

   If DefaultUserOrg Then
      Call SetDefaultUserOrg(mskOrg, txtOrgName, mClsOrg)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearFieldList()
On Error GoTo ErrHandle

   txtAccCode.text = ""
   txtAccName.text = ""
   txtAmount.text = ""
   txtBalance.text = ""
   txtExpName.text = ""
   txtBudgetType.text = ""
   txtRefData.text = ""

   txtExpName.id = ""

   mExpSelectedRow = 0
   s_EXP_D_ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldList")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldList", gErrhandler.LastErrMsg
End Sub

Private Sub SetListMode(ByVal Desc_Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (Desc_Mode)
      Case Initial:

         If iMode = Add Then
            cmdAddList.Visible = True: cmdAddList.Enabled = True
         Else
            cmdAddList.Visible = True: cmdAddList.Enabled = False
         End If

         cmdEditList.Visible = True: cmdEditList.Enabled = False
         cmdDelList.Visible = True: cmdDelList.Enabled = False
         cmdSaveList.Enabled = False: cmdSaveList.Visible = False
         cmdCancelList.Enabled = False: cmdCancelList.Visible = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         grdData.Enabled = True

      Case Ready:

         cmdAddList.Visible = True: cmdAddList.Enabled = True
         cmdEditList.Visible = True: cmdEditList.Enabled = True
         cmdDelList.Visible = True: cmdDelList.Enabled = True
         cmdSaveList.Enabled = False: cmdSaveList.Visible = False
         cmdCancelList.Enabled = False: cmdCancelList.Visible = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         grdData.Enabled = True

      Case Add:

         cmdAddList.Visible = True: cmdAddList.Enabled = False
         cmdEditList.Visible = False: cmdEditList.Enabled = False
         cmdDelList.Visible = False: cmdDelList.Enabled = False

         cmdSaveList.Visible = True: cmdSaveList.Enabled = True
         cmdCancelList.Visible = True: cmdCancelList.Enabled = True
         cmdSave.Enabled = False
         cmdCancel.Enabled = False
         grdData.Enabled = False

      Case edit:

         cmdAddList.Visible = True: cmdAddList.Enabled = False
         cmdEditList.Visible = False: cmdEditList.Enabled = False
         cmdDelList.Visible = False: cmdDelList.Enabled = False
         cmdSaveList.Visible = True: cmdSaveList.Enabled = True
         cmdCancelList.Visible = True: cmdCancelList.Enabled = True
         cmdSave.Enabled = False
         cmdCancel.Enabled = False
         grdData.Enabled = False

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateDetail(Mode As enum_ValidateType) As Boolean
Dim i As Long
On Error GoTo ErrHandle

ValidateDetail = False

   If Trim$(txtAccCode.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else

      If Not LoadACC Then
         mLock.UnlockUI
         If txtAccCode.Visible And txtAccCode.Enabled Then
            txtAccCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If Not LoadGetExp() Then
         mLock.UnlockUI
         If txtAccCode.Visible And txtAccCode.Enabled Then
            txtAccCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
      cboExpItem.text = txtExpName.text
      If clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_P Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_O Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_I Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_H Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_E Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
      End If

''      If txtBudgetType.text = CONST_BUDGET_TYPE_P Then
''            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
''         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_O Then
''            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
''         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_I Then
''            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
''         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_H Then
''            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
''         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_E Then
''            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
''      End If

'      Call clsExp.LoadData_CboExpenseName(cboExpItem, False)
'      Call clsExp.LoadData_ExpenseData(clsExpData)
'      cboExpItem.text = txtExpName.text
'      If clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_P Then
'         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
'      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_O Then
'         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
'      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_I Then
'         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
'      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_H Then
'         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
'      ElseIf clsExpData.EXP_BUDGET_TYPE(cboExpItem.value) = CONST_BUDGET_TYPE_E Then
'         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
'      End If

   End If

   If m_ACC_ID = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If UnFormat_Number(txtAmount.text) <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmount.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmount.Visible = True And txtAmount.Enabled = True Then txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Mode = VALIDATE_INSERT Then
      If Not ChkDupGridData(mCArray, s_EXP_D_ID, grdData.ItemCount + 1, COL.C_EXP_D_ID) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "รายการค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode.Visible And txtAccCode.Enabled Then
            txtAccCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Not (s_PV_TYPE = PV_TYPE_3 And m_F101_TYPE = gDOC_REQ_TYPE_PV) Then
         If ChkDupGridData(mCArray, txtBudgetType.text, grdData.ItemCount + 1, COL.C_BUDGET_TYPE) And mCArray.ItemCount > 0 Then
            Call GetResMsg(0, lblBudgetType.Caption & "ต้องเป็นประเภทเดียวกันทั้งหมด", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtAccCode.Visible And txtAccCode.Enabled Then
               txtAccCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
     End If
   ElseIf Mode = VALIDATE_UPDATE Then
      If Not ChkDupGridData(mCArray, s_EXP_D_ID, grdData.row, COL.C_EXP_D_ID) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "รายการค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode.Visible And txtAccCode.Enabled Then
            txtAccCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Not (s_PV_TYPE = PV_TYPE_3 And m_F101_TYPE = gDOC_REQ_TYPE_PV) Then
            If ChkDupGridData(mCArray, txtBudgetType.text, grdData.row, COL.C_BUDGET_TYPE) And Not mCArray.ItemCount = 1 Then
               Call GetResMsg(0, lblBudgetType.Caption & "ต้องเป็นประเภทเดียวกันทั้งหมด", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtAccCode.Visible And txtAccCode.Enabled Then
                  txtAccCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
     End If
   End If

ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   Dim strTmp As String

   If Not ValidateBudgetYear Then GoTo BEFORE_EXIT

   If Not Validate_Org(mskOrg, True, "หน่วยงาน") Then
      mLock.UnlockUI
      If mskOrg.Visible = True And mskOrg.Enabled = True Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(0).text, True, , lblDate.Caption) Then
      mLock.UnlockUI
      If mskDate(0).Visible = True And mskDate(0).Enabled = True Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If cboBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtF101.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblF101.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF101.Visible = True And txtF101.Enabled = True Then
         txtF101.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If grdData.Rowcount = 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายการรหัสบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      SmtTab.Selected(0) = True
      mLock.UnlockUI
      If cmdAddList.Visible And cmdAddList.Enabled Then
         cmdAddList.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If (m_F101_TYPE = gDOC_REQ_TYPE_PV) Then
      strTmp = "ใบสำคัญจ่าย"
   Else
      strTmp = "พ.1-01"
   End If

   If txtTotalAmt.text <> txtAmt.text Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน" & lblTotal.Caption, vbNewLine & "จำนวนเงินรวมต้องเท่ากับจำนวนเงินใน " & strTmp), , vbExclamation, MSG_TITLE_EXCLAMATION)
      SmtTab.Selected(0) = True
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   If DateCompare(mskDateF101.text, mskDate(0).text) < 0 Then
      Call GetResMsg(0, "วันที่กันเงินงบประมาณต้องไม่น้อยกว่าวันที่บันทึก " & strTmp _
                       , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(0).Enabled And mskDate(0).Visible Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtPlan.text, lblPlan.Caption, 1, 16, True) Then
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If txtPlan.Visible And txtPlan.Enabled Then
         txtPlan.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtProject.text, lblProject.Caption, 1, 16, True) Then
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If txtProject.Visible And txtProject.Enabled Then
         txtProject.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtFundCode.text, lblFundCode.Caption, 1, 16, True) Then
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If txtFundCode.Visible And txtFundCode.Enabled Then
         txtFundCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtMoneyCode.text, lblMoneyCode.Caption, 1, 16, True) Then
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If txtMoneyCode.Visible And txtMoneyCode.Enabled Then
         txtMoneyCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(cboName.text, lblName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If cboName.Visible And cboName.Enabled Then
         cboName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtPosition.text, lblPosition.Caption, 1, 100, True) Then
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If txtPosition.Visible And txtPosition.Enabled Then
         txtPosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(1).text, lblBudgetDate.Caption, True, True) Then
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If mskDate(1).Visible And mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If DateCompare(mskDateF101.text, mskDate(1).text) < 0 Then
      Call GetResMsg(0, "วันที่ลงนามผู้ควบคุมงบประมาณต้องไม่น้อยกว่าวันที่บันทึก " & strTmp _
                       , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      SmtTab.Selected(1) = True
      If mskDate(1).Enabled And mskDate(1).Visible Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   Call cls.AddCombo(cboName)

   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrgName.text = ""
   mskOrg.tag = ""
   Call ClearField(True)
   Call ClearFieldList
   txtF101.text = ""
   rowCount_Ins = 0

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function getFundCode() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   getFundCode = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   txtFundCode.text = SASDGetValue(gSaSc, rcode, "FUND_CODE")
   txtPlan.text = SASDGetValue(gSaSc, rcode, "FUND_ACC_CODE")
   txtProject.text = SASDGetValue(gSaSc, rcode, "FUND_ACC_CODE")

   getFundCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "getFundCode")
   Err.Raise gErrhandler.LastErrNo, "getFundCode", gErrhandler.LastErrMsg
End Function

Private Function GetLastControlBudget(Optional ByVal IgnorOldData As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim retCode As Long

   If Not IgnorOldData Then
      If Trim$(cboName.text) <> "" Or Trim$(txtPosition.text) <> "" Then
         GetLastControlBudget = True
         Exit Function
      End If
   End If

   GetLastControlBudget = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "D") Then GoTo BEFORE_EXIT
   If Not mClsOrg Is Nothing Then
      If mClsOrg.ORG_ID <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A1_GetLastReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, retCode, , False) Then
      If retCode = RET_DATA_NOT_FOUND Then
         cboName.text = ""
         txtPosition.text = ""

         GetLastControlBudget = True
      End If
      GoTo BEFORE_EXIT
   End If

   cboName.text = SASDGetValue(gSaSc, rcode, "CONTROL_BUDGET_NAME")
   txtPosition.text = SASDGetValue(gSaSc, rcode, "CONTROL_BUDGET_POS")

   GetLastControlBudget = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLastControlBudget")
   Err.Raise gErrhandler.LastErrNo, "GetLastControlBudget", gErrhandler.LastErrMsg
End Function

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   Call GetOrgData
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

Private Sub OptRefDoc_Click(Index As Integer)
On Error GoTo ErrHandle

   If iMode <> Add And iMode <> edit Then
      optFlag = Index
      GoTo BEFORE_EXIT
   End If

   If optRefDoc(Index).value And optFlag = Index Then
      GoTo BEFORE_EXIT
   End If

   If MsgBox("ต้องการเปลี่ยนประเภทเอกสาร ใช่หรือไม่", _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo Then
      If optRefDoc(0).value Then
         optRefDoc(1).value = True
      ElseIf optRefDoc(1).value Then
         optRefDoc(0).value = True
      End If
      GoTo BEFORE_EXIT
   End If

   Call CheckRefDocOpt
   optFlag = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptRefDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmtTab_Click(Index As Integer)
On Error GoTo ErrHandle

   Call SetFrameIndex

   Select Case Index
      Case 0
         fraDetail(0).Visible = True
         fraDetail(1).Visible = False

      Case 1
         fraDetail(0).Visible = False
         fraDetail(1).Visible = True

   End Select

   Call SmtTab.ZOrder(1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmtTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetFrameIndex()
On Error GoTo ErrHandle

   Dim i As Long

   For i = 0 To fraDetail.count - 1
      fraDetail(i).Height = 4095
      fraDetail(i).Width = 11505
      fraDetail(i).Left = 90
      fraDetail(i).Top = 2120
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFrameIndex")
   Err.Raise gErrhandler.LastErrNo, "SetFrameIndex", gErrhandler.LastErrMsg
End Sub

Private Sub txtAccCode_Change()
On Error GoTo ErrHandle

   If Not iMode = edit Then
      txtAmount.text = ""
      txtRefData.text = ""
   End If

   txtAccName.text = ""
   txtBalance.text = ""
   txtExpName.text = ""
   txtBudgetType.text = ""
   s_ACC_ID = ""

   txtExpName.id = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateBudgetYear() As Boolean
On Error GoTo ErrHandle

ValidateBudgetYear = False

   If cboBudgetYear.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateBudgetYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "ValidateBudgetYear", gErrhandler.LastErrMsg
End Function

Private Sub txtAccCode_Keypress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Len(Trim$(txtAccCode.text)) = 0 Then GoTo BEFORE_EXIT

   If Not ValidateBudgetYear Then GoTo BEFORE_EXIT

   If Not LoadACC Then
      mLock.UnlockUI
      If txtAccCode.Visible And txtAccCode.Enabled Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not LoadGetExp(True) Then
      mLock.UnlockUI
      If txtAccCode.Visible And txtAccCode.Enabled Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtBudgetType.text = CONST_BUDGET_TYPE_P Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
      ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_O Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
      ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_I Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
      ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_H Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
      ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_E Then
         txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
   End If

   mLock.UnlockUI

   If txtAmount.Enabled And txtAmount.Visible Then
      txtAmount.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub OnF101Change()
On Error GoTo ErrHandle

   Call ClearFieldList
   Call ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnF101Change")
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

   If bMachineDo Then GoTo BEFORE_EXIT

   Call OnF101Change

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

Private Sub CheckRefDocOpt()
On Error GoTo ErrHandle

   If optRefDoc(0).value Then
      lblF101.Caption = "เลขที่ใบสำคัญจ่าย"
      lblDateF101.Caption = "วันที่ใบสำคัญจ่าย"
      cmdAddF101.Enabled = False
      lblReqNo.Visible = False
      txtReqNo.Visible = False

      cmdDetail.Visible = False
      cmdDetail.Enabled = False
   ElseIf optRefDoc(1).value Then
      lblF101.Caption = "เลขที่ พ.1-01"
      lblDateF101.Caption = "วันที่ พ.1-01"
      If iMode = Add Or iMode = edit Then
         cmdAddF101.Enabled = True
      Else
         cmdAddF101.Enabled = False
      End If
      lblReqNo.Visible = True
      txtReqNo.Visible = True

      If (m_F101_TYPE = gDOC_REQ_TYPE_E6 Or m_F101_TYPE = gDOC_REQ_TYPE_E10 Or m_F101_TYPE = gDOC_REQ_TYPE_E11) Then
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
      Else
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
      End If
   End If

   txtF101.text = ""
   mskDateF101.text = ""
   txtAmt.text = ""
   txtReqNo.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckRefDocOpt")
   Err.Raise gErrhandler.LastErrNo, "CheckRefDocOpt", gErrhandler.LastErrMsg
End Sub

Private Sub EnableFormHeader(Optional ByVal pEnable As Boolean = False)
On Error GoTo ErrHandle
   cboBudgetYear.Enabled = pEnable
   mskOrg.Enabled = pEnable
   cmdFind.Enabled = pEnable
   optRefDoc(0).Enabled = pEnable
   optRefDoc(1).Enabled = pEnable
   cmdF101.Enabled = pEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableFormHeader")
   Err.Raise gErrhandler.LastErrNo, "DisableFormHeader", gErrhandler.LastErrMsg
End Sub

Public Sub GetOrgData(Optional ByVal pBlnMacDo As Boolean = False)
On Error GoTo ErrHandle

   Dim oldOrgId As String
   Dim blnOrgNotChange As Boolean
   Dim blnMacDoTemp As Boolean

   blnMacDoTemp = bMachineDo
   bMachineDo = pBlnMacDo
   oldOrgId = ""
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      oldOrgId = mClsOrg.ORG_ID
      If GetOrg_Acc(mClsOrg, mskOrg, IIf(gUser.ORG_CENTER = FLAG_Y, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
         mskOrg.tag = mClsOrg.ORG_ID

         blnOrgNotChange = (oldOrgId = mClsOrg.ORG_ID)
         If mClsOrg.ORG_CENTER = "Y" Then
            Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mClsOrg.ORG_ID, , blnOrgNotChange)
         Else
            Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID, , blnOrgNotChange)
         End If

         s_BUDGET_YEAR = cboBudgetYear.text
         Call defaultMoneyCode
         If Not getFundCode Then
            GoTo BEFORE_EXIT
         End If
         If Not GetLastControlBudget((Not blnOrgNotChange)) Then
            GoTo BEFORE_EXIT
         End If
      Else
         mskOrg.text = gConstOrgFormat
         mskOrg.tag = ""
         mClsOrg.ORG_ID = ""
         mLock.UnlockUI
         If mskOrg.Visible And mskOrg.Enabled Then
            mskOrg.SetFocus
         End If
         txtFundCode.text = ""
      End If
   End If

BEFORE_EXIT:
   bMachineDo = blnMacDoTemp
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgData")
   Err.Raise gErrhandler.LastErrNo, "GetOrgData", gErrhandler.LastErrMsg
End Sub

