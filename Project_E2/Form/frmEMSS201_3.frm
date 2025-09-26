VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS201_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7395
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12180
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7395
   ScaleWidth      =   12180
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   36
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   35
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   11715
      Begin VB.Frame fraTab 
         BackColor       =   &H00C0FFFF&
         Height          =   1995
         Index           =   1
         Left            =   360
         TabIndex        =   38
         Top             =   1020
         Width           =   11595
         Begin GridEX20.GridEX grdGather 
            Height          =   1755
            Left            =   60
            TabIndex        =   39
            Top             =   180
            Width           =   11445
            _ExtentX        =   20188
            _ExtentY        =   3096
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS201_3.frx":0000
            Column(2)       =   "frmEMSS201_3.frx":00C8
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS201_3.frx":016C
            FormatStyle(2)  =   "frmEMSS201_3.frx":024C
            FormatStyle(3)  =   "frmEMSS201_3.frx":03A8
            FormatStyle(4)  =   "frmEMSS201_3.frx":0458
            FormatStyle(5)  =   "frmEMSS201_3.frx":050C
            FormatStyle(6)  =   "frmEMSS201_3.frx":05E4
            FormatStyle(7)  =   "frmEMSS201_3.frx":069C
            ImageCount      =   0
            PrinterProperties=   "frmEMSS201_3.frx":06BC
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   90
         TabIndex        =   37
         Top             =   4260
         Width           =   6615
         _ExtentX        =   11668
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2025
         Index           =   0
         Left            =   90
         TabIndex        =   18
         Top             =   4590
         Width           =   11565
         Begin VB.CommandButton cmdEquipWorkOrg 
            Caption         =   "..."
            Height          =   300
            Left            =   2295
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1260
            Width           =   315
         End
         Begin VB.ComboBox cboEquipWorkType 
            Height          =   315
            ItemData        =   "frmEMSS201_3.frx":0894
            Left            =   1500
            List            =   "frmEMSS201_3.frx":0896
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   900
            Width           =   750
         End
         Begin EMS.SmartTextBox txtEquipWorkOrgName 
            Height          =   315
            Left            =   2640
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1260
            Width           =   3630
            _ExtentX        =   6403
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtEquipWorkTypeName 
            Height          =   315
            Left            =   2265
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   900
            Width           =   4005
            _ExtentX        =   7064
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
         Begin EMS.SmartTextBox txtEquipRentRateY 
            Height          =   315
            Left            =   8310
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   900
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   2
            MaxValue        =   0
            MaxLength       =   4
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
         Begin MSMask.MaskEdBox mskEquipWorkOrg 
            Height          =   300
            Left            =   1500
            TabIndex        =   13
            Top             =   1260
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSetQuantity 
            Height          =   315
            Left            =   3120
            TabIndex        =   4
            Top             =   180
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   99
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1500
            TabIndex        =   3
            Top             =   180
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999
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
         Begin EMS.SmartTextBox txtRenterTypeDesc 
            Height          =   315
            Left            =   1500
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   540
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtMaxUnit 
            Height          =   315
            Left            =   5130
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   180
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   3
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
         Begin EMS.SmartTextBox txtMinUnit 
            Height          =   315
            Left            =   8310
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   180
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEffDate 
            Height          =   315
            Left            =   5130
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   540
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtExpDate 
            Height          =   315
            Left            =   8310
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   540
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtEquipRentRateM 
            Height          =   315
            Left            =   8310
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1260
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   2
            MaxValue        =   0
            MaxLength       =   4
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
         Begin EMS.SmartTextBox txtEquipTransport 
            Height          =   315
            Left            =   1500
            TabIndex        =   40
            Top             =   1620
            Width           =   4770
            _ExtentX        =   8414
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
         Begin VB.Label lblEquipTransport 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ/จัดส่งโดย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   60
            TabIndex        =   41
            Top             =   1620
            Width           =   1395
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   585
            TabIndex        =   34
            Top             =   180
            Width           =   870
         End
         Begin VB.Label lblTotalGather 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมวด"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   3930
            TabIndex        =   33
            Top             =   180
            Width           =   405
         End
         Begin VB.Label lblTotalGather 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   2580
            TabIndex        =   32
            Top             =   180
            Width           =   495
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สิ้นสุด"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   2
            Left            =   6930
            TabIndex        =   31
            Top             =   540
            Width           =   1335
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เริ่มใช้"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   3990
            TabIndex        =   30
            Top             =   540
            Width           =   1095
         End
         Begin VB.Label lblEquipRentType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทค่าเช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   465
            TabIndex        =   29
            Top             =   540
            Width           =   990
         End
         Begin VB.Label lblEquipWorkOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "พื้นที่ปฏิบัติงาน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   60
            TabIndex        =   28
            Top             =   1260
            Width           =   1395
         End
         Begin VB.Label lblEquipRentRate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "อัตราค่าเช่า / ปี"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   7200
            TabIndex        =   27
            Top             =   900
            Width           =   1065
         End
         Begin VB.Label lblEquipRentRate 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   10335
            TabIndex        =   26
            Top             =   900
            Width           =   525
         End
         Begin VB.Label lblEquipWorkType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทงาน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   300
            TabIndex        =   25
            Top             =   900
            Width           =   1155
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เช่าสูงสุด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4470
            TabIndex        =   24
            Top             =   180
            Width           =   615
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเครื่องจักรต่ำสุด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6675
            TabIndex        =   23
            Top             =   180
            Width           =   1590
         End
         Begin VB.Label lblEquipRentRate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "อัตราค่าเช่า / เดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   6915
            TabIndex        =   22
            Top             =   1260
            Width           =   1350
         End
         Begin VB.Label lblEquipRentRate 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   3
            Left            =   10335
            TabIndex        =   21
            Top             =   1260
            Width           =   525
         End
         Begin VB.Label lblMaxUnit 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "คัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5940
            TabIndex        =   20
            Top             =   180
            Width           =   225
         End
         Begin VB.Label lblMinUnit 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "คัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9255
            TabIndex        =   19
            Top             =   180
            Width           =   225
         End
      End
      Begin VB.CommandButton cmdEquipDelete 
         Caption         =   "ลบรายการ"
         Height          =   300
         Left            =   10170
         TabIndex        =   2
         Top             =   4230
         Width           =   1425
      End
      Begin VB.CommandButton cmdEquipAdd 
         Caption         =   "เพิ่มรายการ"
         Height          =   300
         Left            =   8700
         TabIndex        =   1
         Top             =   4230
         Width           =   1425
      End
      Begin GridEX20.GridEX grdEquip 
         Height          =   4035
         Left            =   90
         TabIndex        =   0
         Top             =   150
         Width           =   11565
         _ExtentX        =   20399
         _ExtentY        =   7117
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS201_3.frx":0898
         Column(2)       =   "frmEMSS201_3.frx":0960
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS201_3.frx":0A04
         FormatStyle(2)  =   "frmEMSS201_3.frx":0AE4
         FormatStyle(3)  =   "frmEMSS201_3.frx":0C40
         FormatStyle(4)  =   "frmEMSS201_3.frx":0CF0
         FormatStyle(5)  =   "frmEMSS201_3.frx":0DA4
         FormatStyle(6)  =   "frmEMSS201_3.frx":0E7C
         FormatStyle(7)  =   "frmEMSS201_3.frx":0F34
         ImageCount      =   0
         PrinterProperties=   "frmEMSS201_3.frx":0F54
      End
   End
End
Attribute VB_Name = "frmEMSS201_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private iMode As Enum_ScrMode
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS201_3"
Private Const SCREEN_ID = "EMSS201_3"
Private Const TITLE_NAME = "รายละเอียดการเช่าเครื่องจักรกลแบบเหมาหมวด"
Private mCancel As Boolean
Private mArray As CgrdArray
Private mGrid As CGridEX
Private mArrayGather As CgrdArray
Private mGridGather As CGridEX
Private mTmpArray As CgrdArray
Private m_aWorkType() As tWorkType
Private m_nWorkType As Long
Private mMinQty As Long
Private mMaxQty As Long
Private mRentPermonth As Double
Private mRentPerYear As Double
Private mRateDocNO As String
Private m_nLockFilling As Long
Attribute m_nLockFilling.VB_VarHelpID = -1

Private mBudgetYear As String
Private mSetQty As String
Private mEquipWorkType As String
Private mEquiopOrgCode As String
Private mEquipTransport As String

Private Enum COL_EQUIP_RENT
   Rent_group = 0
   DOH_NO
   RENT_ORG
   CON_EFF_DATE
   CON_END_DATE
   RENT_TIME
   RENT_RATE
   DRIVE_AMT
   SUM_RENT
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   DOH_ID
   EQ_DOH_NO
   count
End Enum
   
Private Enum COL_GATHER
   SEQ
   EQ_DESC
   MAX_QUANTITY
   MIN_QUANTITY
   INSTEAD_GROUP
   CHK_PASS
         
   COUNT_EQUIP
      
   TOT_RATE_AMT
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   RATE_D_ID
   RENT_RATE
   count
End Enum
Private Enum COL_EQUIP
   CHK = 0
   EQ_DESC
   DOH_NO
   EQ_DOH_NO
   EQ_TYPE_NAME
   EQ_CAP_NAME
   EQ_MAKE_NAME
   License_Num
   OWNER_FULLNAME
   RENT_FULLNAME
   DOH_ID
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   count
End Enum
Public Event Refresh()

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property
Public Property Let pSetQty(sVal As String)
   mSetQty = sVal
End Property
Public Property Let pEquipWorkType(sVal As String)
   mEquipWorkType = sVal
End Property
Public Property Let pEquipOrgCode(sVal As String)
   mEquiopOrgCode = sVal
End Property
Public Property Let pEquipTransoprt(sVal As String)
   mEquipTransport = sVal
End Property

Public Property Get pRateDocNO() As String
   pRateDocNO = mRateDocNO
End Property
Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property
Public Property Set pArrayEquip(aVal As CgrdArray)
   Set mTmpArray = aVal
End Property
Public Property Get pArrayEquip() As CgrdArray
   Set pArrayEquip = mArray
End Property


Private Sub cboEquipWorkType_Click()
On Error GoTo ErrHandle
Dim s As String
   Dim i As Long
   
   If cboEquipWorkType.listindex < 0 Then GoTo BEFORE_EXIT
   If UBound(m_aWorkType) < 0 Then GoTo BEFORE_EXIT
   
   For i = 0 To UBound(m_aWorkType)
      If cboEquipWorkType.Text = m_aWorkType(i).sWorkTypeCode Then
         s = m_aWorkType(i).sWorkTypeName
      End If
   Next i
   
   txtEquipWorkTypeName.Text = s
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipWorkType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
      
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEquipAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pData() As String
   Dim tmpArray As CgrdArray
   Dim frm As frmEMSS201_4
   Dim i As Long
   Dim j As Long
   Dim sDohNo As String
   Dim sDohId As String
   Set frm = New frmEMSS201_4
   Set tmpArray = New CgrdArray
   
   If Not Validate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If mArrayGather.ItemCount <= 0 Then
      If Not E2_LstRateForRent Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call CloneCGridArray(mArrayGather, tmpArray)
   
   sDohId = ""
   For i = 1 To mArray.ItemCount
      If sDohId <> "" Then sDohId = sDohId & ","
      sDohId = sDohId & mArray(i, COL_EQUIP_RENT.DOH_ID)
   Next i
   
   frm.pDOhIdNotIn = sDohId
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pMArrayGather = tmpArray
   Load frm
   frm.Show vbModal
   If frm.pCancel Then GoTo BEFORE_EXIT
   Call CloneCGridArray(frm.pMArrayEquip, tmpArray)
   
   
   For i = 1 To tmpArray.ItemCount
      ReDim pData(0 To COL_EQUIP_RENT.count)
      If Val(tmpArray(i, COL_EQUIP.CHK)) = 0 Then GoTo NEXT_LOOP
      
      sDohNo = tmpArray(i, COL_EQUIP.DOH_NO)
   
      If mArray.FindPattern(COL_EQUIP_RENT.DOH_NO, sDohNo) <> 0 Then GoTo NEXT_LOOP
      
      pData(COL_EQUIP_RENT.Rent_group) = tmpArray(i, COL_EQUIP.EQ_DESC)
      pData(COL_EQUIP_RENT.DOH_NO) = tmpArray(i, COL_EQUIP.DOH_NO)
      pData(COL_EQUIP_RENT.RENT_ORG) = tmpArray(i, COL_EQUIP.OWNER_FULLNAME)
      pData(COL_EQUIP_RENT.EQ_TYPE_CODE) = tmpArray(i, COL_EQUIP.EQ_TYPE_CODE)
      pData(COL_EQUIP_RENT.RENT_GROUP_CODE) = tmpArray(i, COL_EQUIP.RENT_GROUP_CODE)
      pData(COL_EQUIP_RENT.RENT_GROUP_NAME) = tmpArray(i, COL_EQUIP.RENT_GROUP_NAME)
      pData(COL_EQUIP_RENT.DOH_ID) = tmpArray(i, COL_EQUIP.DOH_ID)
      pData(COL_EQUIP_RENT.EQ_DOH_NO) = tmpArray(i, COL_EQUIP.EQ_DOH_NO)
      
      mArray.Add pData
NEXT_LOOP:
   Next i
   
   mGrid.Rebind
   Call OngridChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEquipDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Long
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   row = grdEquip.row
   Call mArray.Remove(grdEquip.row)
   Call mGrid.Rebind
   Call OngridChange
   If row > mArray.ItemCount Then row = mArray.ItemCount
   
   grdEquip.row = row
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEquipWorkOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS229

   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   mskEquipWorkOrg.tag = frm.gORG_ID
   mskEquipWorkOrg.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
   txtEquipWorkOrgName.Text = frm.gORG_NAME
   
BEFORE_EXIT:
   If Not frm Is Nothing Then
      Unload frm
      Set frm = Nothing
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frm Is Nothing Then
      Unload frm
      Set frm = Nothing
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipWorkOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

Dim pOrgID As String
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If Not Validate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtBudgetYear.Text <> "" And txtEffDate.Text = "" Then
      If Not E2_LstRateForRent Then
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Lengh(txtSetQuantity.Text, "จำนวน", 1, 2, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtSetQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Val(txtSetQuantity.Text) <= 0 Then
      MsgBox "จำนวนชุดไม่ถูกต้อง (ต้องมีค่ามากกว่า 0) ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtSetQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Validate_Lengh(cboEquipWorkType.Text, "รหัสประเภทงาน", 1, 1, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      cboEquipWorkType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtEquipWorkOrgName.Text = "" And mskEquipWorkOrg.Text <> gConstOrgFormat Then

      If Not modLookup.GetOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskEquipWorkOrg) Then
         mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
         mskEquipWorkOrg.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      mskEquipWorkOrg.tag = pOrgID
      mskEquipWorkOrg.Text = Format_Org(pOrgCode & pOrgSubCode)
      txtEquipWorkOrgName.Text = pOrgName
   
   End If
   If Not Validate_Lengh(txtEquipWorkOrgName.Text, "พื้นที่ปฏิบัติงาน", 1, 100, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      mskEquipWorkOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Lengh(txtEquipTransport.Text, "หมายเหตุ/จัดส่งโดย", 1, 50, False) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtEquipTransport.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Val(txtMinUnit.Text) > mArray.ItemCount Then
      MsgBox "ข้อมูลเครื่องจักรกลที่ต้องการเช่าเหมาหมวดไม่ถูกต้อง ต้องมีจำนวนมากกว่า จำนวนเครื่องจักรต่ำสุด ( " & txtMinUnit.Text & " )", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      cmdEquipAdd.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Val(txtMaxUnit.Text) < mArray.ItemCount Then
      MsgBox "ข้อมูลเครื่องจักรกลที่ต้องการเช่าเหมาหมวดไม่ถูกต้อง ต้องมีจำนวนไม่เกิน จำนวนเช่าสูงสุด ( " & txtMaxUnit.Text & " )", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      cmdEquipDelete.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   mCancel = False
   RaiseEvent Refresh
   Me.Hide
   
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
   

   Call SetUI
   SendKeys "{tab}"
   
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

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Long
Call LockFilling
   Call InitForm_Style(Me, True, True, True)
   
   txtEquipRentRateY.InputStyle = eCurrency
   txtEquipRentRateY.MaxLength = 20
   txtEquipRentRateY.MaxValue = 9999999999999.99
   
   txtEquipRentRateM.InputStyle = eCurrency
   txtEquipRentRateM.MaxLength = 20
   txtEquipRentRateM.MaxValue = 9999999999999.99
   
   stbDetail.AddMenu "รายระเอียดอัตราค่าเช่าแบบเหมาหมวด"
   stbDetail.AddMenu "รายละเอียดชุดเครื่องจักรกล"
   stbDetail.ShowMenu
   stbDetail.Left = 90
   stbDetail.Top = 4260
   Call stbDetail.ZOrder(1)
      
   For i = 0 To fraTab.count - 1
      With fraTab(i)
      .BackColor = COLOR_TAB_PANEL
      .Width = 11565
      .Height = 2025
      .Left = stbDetail.Left
      .Top = stbDetail.Top + 330
      .Visible = False
      End With
   Next i
   Call stbDetail.Click_Tab(0)
   
   If Not E2_LstWorkType(m_aWorkType, m_nWorkType) Then GoTo BEFORE_EXIT
   
   cboEquipWorkType.Clear
   txtEquipWorkTypeName.Text = ""
   For i = 0 To m_nWorkType - 1
      If m_aWorkType(i).sWorkTypeCode = "W" Or m_aWorkType(i).sWorkTypeCode = "C" Or m_aWorkType(i).sWorkTypeCode = "V" Then
         cboEquipWorkType.AddItem m_aWorkType(i).sWorkTypeCode
      End If
   Next
   
   
   Call InitGather
   Call InitGrdEquip
   
   txtBudgetYear.Text = mBudgetYear
   If txtBudgetYear.Text <> "" Then Call E2_LstRateForRent

   txtSetQuantity.Text = mSetQty: Call OnSetQuantityChange
   
   cboEquipWorkType.listindex = mEquipWorkType
   
   mskEquipWorkOrg.Text = mEquiopOrgCode
   If mskEquipWorkOrg.Text <> gConstOrgFormat Then Call GetOrg
   txtEquipTransport.Text = mEquipTransport
   
   
   Call CloneMarray(mTmpArray, mArray)
   mGrid.Rebind
   Call OngridChange
      
   i = 0
   
   txtBudgetYear.TabIndex = i: i = i + 1
   txtSetQuantity.TabIndex = i: i = i + 1
   txtMaxUnit.TabIndex = i: i = i + 1
   txtMinUnit.TabIndex = i: i = i + 1
   txtRenterTypeDesc.TabIndex = i: i = i + 1
   txtEffDate.TabIndex = i: i = i + 1
   txtExpDate.TabIndex = i: i = i + 1
   cboEquipWorkType.TabIndex = i: i = i + 1
   txtEquipWorkTypeName.TabIndex = i: i = i + 1
   txtEquipRentRateY.TabIndex = i: i = i + 1
   mskEquipWorkOrg.TabIndex = i: i = i + 1
   cmdEquipWorkOrg.TabIndex = i: i = i + 1
   txtEquipWorkOrgName.TabIndex = i: i = i + 1
   txtEquipRentRateM.TabIndex = i: i = i + 1
   txtEquipTransport.TabIndex = i: i = i + 1
   cmdEquipAdd.TabIndex = i: i = i + 1
   cmdEquipDelete.TabIndex = i: i = i + 1
   cmdSave.TabIndex = i: i = i + 1
   cmdCancel.TabIndex = i: i = i + 1
   
   
   mCancel = True
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub


Private Sub InitGather()
On Error GoTo ErrHandle
Dim aColumn() As GXColumn
Dim nColumn As Long
Dim nTotalWidth As Long
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdGather, True, True, True)
   
   
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รหัส - กลุ่มเครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "เช่าสูงสุด(คัน)", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "เช่าต่ำสุด(คัน)", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รหัส - กลุ่มเครื่องจักรกลทดแทน", 4, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "CHK_PASS", 0, jgexAlignLeft, , , False)
   nTotalWidth = 15
   
   Call CrateGrid(grdGather, aColumn, nTotalWidth)
   
   Set mArrayGather = New CgrdArray
   Call mArrayGather.init(COL_GATHER.count)
   
   Set mGridGather = New CGridEX
   Call mGridGather.InitObject(grdGather, mArrayGather, , False)

   mGridGather.AutoSortColumn = False
   mGridGather.NotColumnResize = True
   grdGather.AllowEdit = False
   
   Set fmtCon = grdGather.FmtConditions.Add(COL_GATHER.CHK_PASS + 1, jgexEqual, "N")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGather")
   Err.Raise gErrhandler.LastErrNo, "InitGather", gErrhandler.LastErrMsg
End Sub
Private Sub InitGrdEquip()
On Error GoTo ErrHandle
Dim aColumn() As GXColumn
Dim nColumn As Long
Dim nTotalWidth As Long

   Call Grid_Init_Default(grdEquip, True, True, True)
   
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 4, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "วันที่ต้องการใช้", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ต้องการเช่าถึง", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ระยะเวลาเช่า", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "อัตราค่าเช่า", 3, jgexAlignRight)
   
   nTotalWidth = 14
   
   Call CrateGrid(grdEquip, aColumn, nTotalWidth)
   
   Set mArray = New CgrdArray
   Call mArray.init(COL_EQUIP_RENT.count)
   
   Set mGrid = New CGridEX
   Call mGrid.InitObject(grdEquip, mArray, , False)

   mGrid.AutoSortColumn = False
   mGrid.NotColumnResize = True
   grdEquip.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEquip")
   Err.Raise gErrhandler.LastErrNo, "InitGrdEquip", gErrhandler.LastErrMsg
End Sub
Private Sub OngridChange()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim j As Long
   
   Dim chkStr1 As String
   Dim chkStr2 As String
   
   Dim totoalRent As Double
   
   If mArray.ItemCount = 0 Then
      cmdEquipDelete.Visible = False
   Else
      cmdEquipDelete.Visible = True
   End If
   cmdEquipAdd.Visible = True
   
   
   For j = 1 To mArrayGather.ItemCount
      mArrayGather(j, COL_GATHER.COUNT_EQUIP) = "0"
   Next j
   
   
   For i = 1 To mArray.ItemCount
      For j = 1 To mArrayGather.ItemCount
         chkStr1 = mArray(i, COL_EQUIP_RENT.EQ_TYPE_CODE) & "-" & mArray(i, COL_EQUIP_RENT.RENT_GROUP_CODE)
         chkStr2 = mArrayGather(j, COL_GATHER.EQ_TYPE_CODE) & "-" & mArrayGather(j, COL_GATHER.RENT_GROUP_CODE)
         chkStr2 = chkStr2 & "," & mArrayGather(j, COL_GATHER.INSTEAD_GROUP)
         If InStr(1, chkStr2, chkStr1) <> 0 Then
            mArrayGather(j, COL_GATHER.COUNT_EQUIP) = Val(mArrayGather(j, COL_GATHER.COUNT_EQUIP)) + 1
            Exit For
         End If
      Next j
   Next i
   
   For i = 1 To mArrayGather.ItemCount
      If Val(mArrayGather(i, COL_GATHER.MIN_QUANTITY)) <= Val(mArrayGather(i, COL_GATHER.COUNT_EQUIP)) And Val(mArrayGather(i, COL_GATHER.COUNT_EQUIP)) <= Val(mArrayGather(i, COL_GATHER.MAX_QUANTITY)) Then
         mArrayGather(i, COL_GATHER.CHK_PASS) = "Y"
      Else
         mArrayGather(i, COL_GATHER.CHK_PASS) = "N"
      End If
   Next i
   totoalRent = 0
   For i = 1 To mArray.ItemCount
      For j = 1 To mArrayGather.ItemCount
         chkStr1 = mArray(i, COL_EQUIP_RENT.EQ_TYPE_CODE) & "-" & mArray(i, COL_EQUIP_RENT.RENT_GROUP_CODE)
         chkStr2 = mArrayGather(j, COL_GATHER.EQ_TYPE_CODE) & "-" & mArrayGather(j, COL_GATHER.RENT_GROUP_CODE)
         chkStr2 = chkStr2 & "," & mArrayGather(j, COL_GATHER.INSTEAD_GROUP)
         If InStr(1, chkStr2, chkStr1) <> 0 Then
            mArray(i, COL_EQUIP_RENT.RENT_RATE) = CDbl(mArrayGather(j, COL_GATHER.TOT_RATE_AMT)) / CDbl(mArrayGather(j, COL_GATHER.MAX_QUANTITY)) '* CDbl(mArrayGather(j, COL_GATHER.COUNT_EQUIP))
            totoalRent = totoalRent + CDbl(mArray(i, COL_EQUIP_RENT.RENT_RATE))
            mArray(i, COL_EQUIP_RENT.RENT_RATE) = Format_Number(mArray(i, COL_EQUIP_RENT.RENT_RATE))
            mArray(i, COL_EQUIP_RENT.DRIVE_AMT) = "0.00"
            mArray(i, COL_EQUIP_RENT.SUM_RENT) = mArray(i, COL_EQUIP_RENT.RENT_RATE)
         End If
      Next j
   Next i
   
   txtEquipRentRateY.Text = Format_Number(CStr(totoalRent))
   txtEquipRentRateM.Text = Format_Number(CStr(totoalRent / 12))
      
   mGrid.Rebind
   mGridGather.Rebind
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OngridChange")
   Err.Raise gErrhandler.LastErrNo, "OngridChange", gErrhandler.LastErrMsg
End Sub
Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
   txtBudgetYear.Locked = Not bVal
   txtSetQuantity.Locked = Not bVal
   cboEquipWorkType.Enabled = bVal
   mskEquipWorkOrg.Enabled = bVal
   cmdEquipWorkOrg.Enabled = bVal
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   Err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetIMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If sMode = Ready And mArray.ItemCount <= 0 Then sMode = initial
   
   Select Case sMode
      Case initial
         Call EnableControl(False)
      Case Add, edit
         Call EnableControl(True)
      Case Ready
         Call EnableControl(False)
   End Select
   Call OngridChange
   Call SetMode(Me, sMode)
   iMode = sMode
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   Err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Sub


Private Sub mFrmEmss201_Refresh()

End Sub

Private Sub mskEquipWorkOrg_Change()
On Error GoTo ErrHandle

   txtEquipWorkOrgName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipWorkOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskEquipWorkOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskEquipWorkOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipWorkOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GetOrg()
On Error GoTo ErrHandle
Dim pOrgID As String
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgName As String


   If Not modLookup.GetOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskEquipWorkOrg) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      mskEquipWorkOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   mskEquipWorkOrg.tag = pOrgID
   mskEquipWorkOrg.Text = Format_Org(pOrgCode & pOrgSubCode)
   txtEquipWorkOrgName.Text = pOrgName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   Err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Sub
Private Sub mskEquipWorkOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Validate_Org(mskEquipWorkOrg, , lblEquipWorkOrg.Caption) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      mskEquipWorkOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call GetOrg
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipWorkOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetail_Click(index As Integer)
On Error GoTo ErrHandle
   Dim i As Long
   
   For i = 0 To fraTab.count - 1
      fraTab(i).Visible = False
   Next i
   fraTab(index).Visible = True
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGatherDetail()
On Error GoTo ErrHandle
   If IsFilling Then GoTo BEFORE_EXIT
   
   mMinQty = 0
   mMaxQty = 0
   mRentPermonth = 0
   mRentPerYear = 0
      
   txtRenterTypeDesc.Text = ""
   txtMaxUnit.Text = ""
   txtMinUnit.Text = ""
   txtEffDate.Text = ""
   txtExpDate.Text = ""
   txtEquipRentRateM.Text = ""
   txtEquipRentRateY.Text = ""
   
   If mArrayGather.ItemCount > 0 Then
      mArrayGather.Clear
      mGridGather.Rebind
   End If
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGrid.Rebind
   End If
      
      
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGatherDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearGatherDetail", gErrhandler.LastErrMsg
End Sub
Private Function E2_LstRateForRent() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData() As String
   
   Set cls = New clsPipeData
   pSASD = gSASc.SASDAlloc
   
   mArrayGather.Clear
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_LstRateForRent", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   txtEffDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "EFF_DATE"))
   txtExpDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "EXP_DATE"))
   txtRenterTypeDesc.Text = "รายปี"
   mMaxQty = CDbl(gSASc.SASDGetValue(rcode, "TOT_MAX_QTY"))
   mMinQty = CDbl(gSASc.SASDGetValue(rcode, "TOT_MIN_QTY"))
   mRentPerYear = CDbl(gSASc.SASDGetValue(rcode, "TOT_RENT_PER_YY"))
   mRentPermonth = CDbl(gSASc.SASDGetValue(rcode, "TOT_RENT_PER_MM"))
   mRateDocNO = gSASc.SASDGetValue(rcode, "DOC_NO")
      
   RowCount = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   
   Call cls.init(gSASc, RowPipe, RowCount, COL_GATHER.count, rcode)

   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")
      ReDim pData(0 To COL_GATHER.count) As String
      pData(COL_GATHER.SEQ) = i + 1
      pData(COL_GATHER.RATE_D_ID) = cls.GetValue(i)
      pData(COL_GATHER.EQ_TYPE_CODE) = cls.GetValue(i)
      pData(COL_GATHER.RENT_GROUP_CODE) = cls.GetValue(i)
      pData(COL_GATHER.RENT_GROUP_NAME) = cls.GetValue(i)
      pData(COL_GATHER.MAX_QUANTITY) = cls.GetValue(i)
      pData(COL_GATHER.MIN_QUANTITY) = cls.GetValue(i)
      pData(COL_GATHER.TOT_RATE_AMT) = cls.GetValue(i)
      pData(COL_GATHER.COUNT_EQUIP) = "0"
      pData(COL_GATHER.CHK_PASS) = "N"
      pData(COL_GATHER.INSTEAD_GROUP) = gSASc.SASDGetValue(rcode, "INSTEAD_GROUP[" & i & "]")
      
      pData(COL_GATHER.EQ_DESC) = pData(COL_GATHER.EQ_TYPE_CODE) & "-" & pData(COL_GATHER.RENT_GROUP_CODE) & " " & pData(COL_GATHER.RENT_GROUP_NAME)
      
      pData(COL_GATHER.RENT_RATE) = CDbl(pData(COL_GATHER.TOT_RATE_AMT)) / CDbl(pData(COL_GATHER.MAX_QUANTITY))
      
      mArrayGather.Add pData
   Next i

   
   Call OnSetQuantityChange
   Call OngridChange
   E2_LstRateForRent = True
BEFORE_EXIT:
   mGridGather.Rebind
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E2_LstRateForRent")
   Err.Raise gErrhandler.LastErrNo, "E2_LstRateForRent", gErrhandler.LastErrMsg
End Function
Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   
   If txtEffDate.Text <> "" Then Call ClearGatherDetail
   Call ClearGatherDetail
   
BEFORE_EXIT:
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Validate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call E2_LstRateForRent
   Call OngridChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSetQuantity_Change()
On Error GoTo ErrHandle
   Call OnSetQuantityChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSetQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnSetQuantityChange()
On Error GoTo ErrHandle
   
   txtMaxUnit.Text = CDbl(UnFormat_Number(txtSetQuantity.Text)) * mMaxQty
   txtMinUnit.Text = CDbl(UnFormat_Number(txtSetQuantity.Text)) * mMinQty
'   txtEquipRentRateY.Text = CDbl(UnFormat_Number(txtSetQuantity.Text)) * mRentPerYear
'   txtEquipRentRateM.Text = CDbl(UnFormat_Number(txtSetQuantity.Text)) * mRentPermonth
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnSetQuantityChange")
   Err.Raise gErrhandler.LastErrNo, "OnSetQuantityChange", gErrhandler.LastErrMsg
End Sub



Private Function IsFilling() As Boolean
   IsFilling = (m_nLockFilling > 0)
End Function
Private Sub LockFilling()
   m_nLockFilling = m_nLockFilling + 1
End Sub
Private Sub UnLockFilling()
   m_nLockFilling = m_nLockFilling - 1
End Sub

