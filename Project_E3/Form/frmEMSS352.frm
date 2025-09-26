VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS352 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7140
   ClientLeft      =   1770
   ClientTop       =   1515
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7140
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin EMS_Control.SmartTab SmartTab1 
      Height          =   375
      Left            =   30
      TabIndex        =   15
      Top             =   2250
      Width           =   11535
      _ExtentX        =   20346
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
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10500
      TabIndex        =   39
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Frame fraHeader 
      BackColor       =   &H00FFFFFF&
      Caption         =   "หน่วยบริการหล่อลื่น"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   2115
      Left            =   0
      TabIndex        =   43
      Top             =   60
      Width           =   11655
      Begin VB.CommandButton cmdDropUnit 
         Caption         =   "ยุบหน่วยบริการ"
         Height          =   300
         Left            =   6020
         TabIndex        =   89
         Top             =   1740
         Width           =   1455
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "จัดทำ พ.6-07 เดือนถัดไป"
         Height          =   300
         Left            =   60
         TabIndex        =   8
         Top             =   1740
         Width           =   1905
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หัวหน้าหน่วยบริการหล่อลื่น"
         ForeColor       =   &H00FF0000&
         Height          =   1065
         Left            =   5340
         TabIndex        =   66
         Top             =   270
         Width           =   3225
         Begin VB.CommandButton cmdServiceBossDate 
            Height          =   300
            Left            =   1980
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   660
            Width           =   300
         End
         Begin MSMask.MaskEdBox mskServiceBossDate 
            Height          =   300
            Left            =   660
            TabIndex        =   6
            Top             =   660
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboServiceBossName 
            Height          =   315
            Left            =   210
            TabIndex        =   93
            Top             =   270
            Width           =   2760
            _ExtentX        =   4868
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
         Begin VB.Label lblDate2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Left            =   240
            TabIndex        =   67
            Top             =   660
            Width           =   375
         End
      End
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   11190
         TabIndex        =   1
         Top             =   360
         Width           =   300
      End
      Begin VB.CommandButton cmdDocDate 
         Height          =   300
         Left            =   11190
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   690
         Width           =   300
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   300
         Left            =   5010
         TabIndex        =   12
         Top             =   1740
         Width           =   975
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   4005
         TabIndex        =   11
         Top             =   1740
         Width           =   975
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9390
         TabIndex        =   13
         Top             =   1740
         Width           =   1100
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   300
         Left            =   3005
         TabIndex        =   10
         Top             =   1740
         Width           =   975
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   1990
         TabIndex        =   9
         Top             =   1740
         Width           =   975
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   9360
         TabIndex        =   0
         Top             =   360
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10500
         TabIndex        =   14
         Top             =   1740
         Width           =   1100
      End
      Begin MSMask.MaskEdBox mskDocDate 
         Height          =   300
         Left            =   9870
         TabIndex        =   2
         Top             =   690
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   3600
         TabIndex        =   5
         Top             =   300
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin VB.ComboBox cboMonth 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1500
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   300
         Width           =   1635
      End
      Begin VB.CommandButton cmdCancelDropUnit 
         Caption         =   "ยกเลิกยุบหน่วยบริการ"
         Height          =   300
         Left            =   7500
         TabIndex        =   88
         Top             =   1740
         Width           =   1725
      End
      Begin VB.CommandButton cmdServiceUnit 
         Caption         =   "รายละเอียดการยุบ"
         Height          =   300
         Left            =   6020
         TabIndex        =   87
         Top             =   1740
         Width           =   1455
      End
      Begin EMS.ComboSelect cboServiceName1 
         Height          =   315
         Left            =   1500
         TabIndex        =   90
         Top             =   690
         Width           =   2790
         _ExtentX        =   4921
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
      Begin EMS.ComboSelect cboServiceName2 
         Height          =   315
         Left            =   1500
         TabIndex        =   91
         Top             =   1020
         Width           =   2790
         _ExtentX        =   4921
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
      Begin EMS.ComboSelect cboServiceName3 
         Height          =   315
         Left            =   1500
         TabIndex        =   92
         Top             =   1350
         Width           =   2790
         _ExtentX        =   4921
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
      Begin VB.Label lblYearMonth 
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   480
         TabIndex        =   79
         Top             =   300
         Width           =   3615
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ศ."
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3225
         TabIndex        =   78
         Top             =   300
         Width           =   330
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   9390
         TabIndex        =   48
         Top             =   690
         Width           =   435
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   8940
         TabIndex        =   47
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label52 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "พนักงานหล่อลื่น 1."
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   46
         Top             =   690
         Width           =   1335
      End
      Begin VB.Label Label51 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "2."
         Height          =   255
         Left            =   1260
         TabIndex        =   45
         Top             =   1020
         Width           =   195
      End
      Begin VB.Label Label50 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "3."
         Height          =   255
         Left            =   1260
         TabIndex        =   44
         Top             =   1350
         Width           =   195
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   540
         TabIndex        =   77
         Top             =   330
         Width           =   855
      End
   End
   Begin VB.Frame fra2 
      BackColor       =   &H00E8EFE0&
      Height          =   3945
      Left            =   0
      TabIndex        =   41
      Top             =   2640
      Visible         =   0   'False
      Width           =   11625
      Begin VB.CommandButton cmdShowDetail 
         Caption         =   "แสดงรายละเอียด"
         Height          =   300
         Left            =   4740
         TabIndex        =   106
         Top             =   3600
         Width           =   2000
      End
      Begin VB.CommandButton cmdPetrolReq 
         Caption         =   "รับน้ำมันจากใบสั่งจ่ายน้ำมัน (พ.1-03)"
         Height          =   300
         Left            =   120
         TabIndex        =   105
         Top             =   3600
         Width           =   3015
      End
      Begin VB.CommandButton cmdPetrolTransfer 
         Caption         =   "รับโอนน้ำมัน"
         Height          =   300
         Left            =   3210
         TabIndex        =   104
         Top             =   3600
         Width           =   1455
      End
      Begin VB.CommandButton cmdAdd2 
         Caption         =   "เพิ่มรายการ"
         Height          =   300
         Left            =   10380
         TabIndex        =   29
         Top             =   1950
         Width           =   1155
      End
      Begin VB.CommandButton cmdEdit2 
         Caption         =   "แก้ไขรายการ"
         Height          =   300
         Left            =   10380
         TabIndex        =   30
         Top             =   2310
         Width           =   1155
      End
      Begin VB.CommandButton cmdDelete2 
         Caption         =   "ลบรายการ"
         Height          =   300
         Left            =   10380
         TabIndex        =   31
         Top             =   2670
         Width           =   1155
      End
      Begin VB.CommandButton cmdSave2 
         Caption         =   "บันทึกรายการ"
         Height          =   300
         Left            =   9150
         TabIndex        =   32
         Top             =   1950
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel2 
         Caption         =   "ยกเลิกรายการ"
         Height          =   300
         Left            =   9150
         TabIndex        =   33
         Top             =   2310
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData2 
         Height          =   1665
         Left            =   120
         TabIndex        =   19
         Top             =   180
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   2937
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   10
         Column(1)       =   "frmEMSS352.frx":0000
         Column(2)       =   "frmEMSS352.frx":0124
         Column(3)       =   "frmEMSS352.frx":0228
         Column(4)       =   "frmEMSS352.frx":032C
         Column(5)       =   "frmEMSS352.frx":0454
         Column(6)       =   "frmEMSS352.frx":0568
         Column(7)       =   "frmEMSS352.frx":0670
         Column(8)       =   "frmEMSS352.frx":0774
         Column(9)       =   "frmEMSS352.frx":0878
         Column(10)      =   "frmEMSS352.frx":0978
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS352.frx":0A80
         FormatStyle(2)  =   "frmEMSS352.frx":0B60
         FormatStyle(3)  =   "frmEMSS352.frx":0CBC
         FormatStyle(4)  =   "frmEMSS352.frx":0D6C
         FormatStyle(5)  =   "frmEMSS352.frx":0E20
         FormatStyle(6)  =   "frmEMSS352.frx":0EF8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS352.frx":0FB0
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E8EFE0&
         Height          =   1695
         Left            =   120
         TabIndex        =   20
         Top             =   1830
         Width           =   8955
         Begin VB.OptionButton optRecNo 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่บันทึก"
            Height          =   255
            Left            =   120
            TabIndex        =   24
            Top             =   1260
            Width           =   1155
         End
         Begin VB.CommandButton cmdP104 
            Caption         =   "..."
            Height          =   300
            Left            =   3390
            TabIndex        =   25
            Top             =   907
            Width           =   300
         End
         Begin VB.CommandButton cmdPetrolGrade 
            Caption         =   "..."
            Height          =   300
            Left            =   7290
            TabIndex        =   22
            Top             =   187
            Width           =   300
         End
         Begin EMS.SmartTextBox txtRefDocNo 
            Height          =   315
            Left            =   1320
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   900
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtRecQuantity 
            Height          =   315
            Left            =   7110
            TabIndex        =   28
            Top             =   1260
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   8
            MaxValue        =   999999999
            MaxLength       =   13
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
         Begin EMS.SmartTextBox txtUnitPrice 
            Height          =   315
            Left            =   5220
            TabIndex        =   27
            Top             =   1260
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtPetrolGradeCode 
            Height          =   315
            Left            =   5220
            TabIndex        =   21
            Top             =   180
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   80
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
         Begin EMS.SmartTextBox txtPetrolGradeDesc 
            Height          =   315
            Left            =   5220
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   540
            Width           =   3585
            _ExtentX        =   6324
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtRecNo 
            Height          =   315
            Left            =   1320
            TabIndex        =   26
            Top             =   1260
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin VB.OptionButton optP104 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่ใบเบิก"
            Height          =   255
            Left            =   120
            TabIndex        =   23
            Top             =   900
            Width           =   1155
         End
         Begin EMS.SmartTextBox txtReqDocNo 
            Height          =   315
            Left            =   1320
            TabIndex        =   100
            TabStop         =   0   'False
            Top             =   180
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtTransferDocNo 
            Height          =   315
            Left            =   1320
            TabIndex        =   101
            TabStop         =   0   'False
            Top             =   540
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtGroup 
            Height          =   315
            Left            =   5220
            TabIndex        =   108
            TabStop         =   0   'False
            Top             =   900
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มน้ำมัน"
            Height          =   195
            Left            =   4425
            TabIndex        =   109
            Top             =   930
            Width           =   720
         End
         Begin VB.Label lblReqDocNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบสั่งจ่าย"
            Height          =   255
            Left            =   210
            TabIndex        =   103
            Top             =   210
            Width           =   1005
         End
         Begin VB.Label lblTransferDocNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่การโอน"
            Height          =   255
            Left            =   210
            TabIndex        =   102
            Top             =   570
            Width           =   1005
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อชนิดน้ำมัน"
            Height          =   255
            Left            =   4140
            TabIndex        =   54
            Top             =   540
            Width           =   1005
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสชนิดน้ำมัน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4050
            TabIndex        =   53
            Top             =   180
            Width           =   1095
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อหน่วย"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4110
            TabIndex        =   51
            Top             =   1290
            Width           =   1035
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   6450
            TabIndex        =   50
            Top             =   1290
            Width           =   615
         End
      End
   End
   Begin VB.Frame fra4 
      BackColor       =   &H00E8EFE0&
      Height          =   3945
      Left            =   0
      TabIndex        =   65
      Top             =   2640
      Width           =   11655
      Begin VB.CommandButton cmdPetrolGrade2 
         Caption         =   "..."
         Height          =   300
         Left            =   3360
         TabIndex        =   80
         TabStop         =   0   'False
         Top             =   187
         Width           =   300
      End
      Begin VB.CommandButton cmdOilPayEdit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   90
         TabIndex        =   38
         Top             =   3600
         Visible         =   0   'False
         Width           =   1100
      End
      Begin GridEX20.GridEX grdData4 
         Height          =   2625
         Left            =   60
         TabIndex        =   37
         Top             =   930
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   4630
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   14
         Column(1)       =   "frmEMSS352.frx":1188
         Column(2)       =   "frmEMSS352.frx":12B0
         Column(3)       =   "frmEMSS352.frx":13B4
         Column(4)       =   "frmEMSS352.frx":14B4
         Column(5)       =   "frmEMSS352.frx":15B4
         Column(6)       =   "frmEMSS352.frx":16BC
         Column(7)       =   "frmEMSS352.frx":17E0
         Column(8)       =   "frmEMSS352.frx":18E8
         Column(9)       =   "frmEMSS352.frx":19E0
         Column(10)      =   "frmEMSS352.frx":1ADC
         Column(11)      =   "frmEMSS352.frx":1BE0
         Column(12)      =   "frmEMSS352.frx":1CE8
         Column(13)      =   "frmEMSS352.frx":1DF0
         Column(14)      =   "frmEMSS352.frx":1EE8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS352.frx":1FFC
         FormatStyle(2)  =   "frmEMSS352.frx":2158
         FormatStyle(3)  =   "frmEMSS352.frx":2208
         FormatStyle(4)  =   "frmEMSS352.frx":22BC
         FormatStyle(5)  =   "frmEMSS352.frx":2394
         FormatStyle(6)  =   "frmEMSS352.frx":244C
         ImageCount      =   0
         PrinterProperties=   "frmEMSS352.frx":252C
      End
      Begin EMS.SmartTextBox txtPetrolGradeCode2 
         Height          =   315
         Left            =   1260
         TabIndex        =   81
         Top             =   180
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   80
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
      Begin EMS.SmartTextBox txtPetrolGradeDesc2 
         Height          =   315
         Left            =   5610
         TabIndex        =   82
         TabStop         =   0   'False
         Top             =   180
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtUnitShortName2 
         Height          =   315
         Left            =   5610
         TabIndex        =   85
         TabStop         =   0   'False
         Top             =   540
         Width           =   585
         _ExtentX        =   1032
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtGroup2 
         Height          =   315
         Left            =   1260
         TabIndex        =   111
         TabStop         =   0   'False
         Top             =   540
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "กลุ่มน้ำมัน"
         Height          =   195
         Left            =   480
         TabIndex        =   110
         Top             =   600
         Width           =   720
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         Height          =   255
         Left            =   4680
         TabIndex        =   86
         Top             =   570
         Width           =   855
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสชนิดน้ำมัน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   150
         TabIndex        =   84
         Top             =   210
         Width           =   1065
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อชนิดน้ำมัน"
         Height          =   255
         Left            =   4650
         TabIndex        =   83
         Top             =   210
         Width           =   915
      End
   End
   Begin VB.Frame fra5 
      BackColor       =   &H00E8EFE0&
      Height          =   3945
      Left            =   60
      TabIndex        =   94
      Top             =   2640
      Visible         =   0   'False
      Width           =   11595
      Begin VB.CommandButton cmdAdjustPetro 
         Caption         =   "เพิ่มการปรับยอดจ่าย"
         Height          =   300
         Left            =   3720
         TabIndex        =   107
         Top             =   3510
         Width           =   1755
      End
      Begin VB.CommandButton cmdAddPetrolTransfer 
         Caption         =   "เพิ่มการโอนน้ำมัน"
         Height          =   300
         Left            =   120
         TabIndex        =   98
         Top             =   3510
         Width           =   1755
      End
      Begin VB.CommandButton cmdAddPetrolReturn 
         Caption         =   "เพิ่มการคืนน้ำมัน"
         Height          =   300
         Left            =   1920
         TabIndex        =   97
         Top             =   3510
         Width           =   1755
      End
      Begin VB.CommandButton cmdPetrolDetail 
         Caption         =   "แสดงรายละเอียด"
         Height          =   300
         Left            =   5550
         TabIndex        =   96
         Top             =   3510
         Width           =   1755
      End
      Begin VB.CommandButton cmdSearchPetrolTransfer 
         Caption         =   "สืบค้นการโอน-รับโอน"
         Height          =   300
         Left            =   7350
         TabIndex        =   95
         Top             =   3510
         Width           =   1755
      End
      Begin GridEX20.GridEX grdData5 
         Height          =   3165
         Left            =   90
         TabIndex        =   99
         Top             =   210
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   5583
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS352.frx":2704
         Column(2)       =   "frmEMSS352.frx":27CC
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS352.frx":2870
         FormatStyle(2)  =   "frmEMSS352.frx":2950
         FormatStyle(3)  =   "frmEMSS352.frx":2AAC
         FormatStyle(4)  =   "frmEMSS352.frx":2B5C
         FormatStyle(5)  =   "frmEMSS352.frx":2C10
         FormatStyle(6)  =   "frmEMSS352.frx":2CE8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS352.frx":2DA0
      End
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   3945
      Left            =   60
      TabIndex        =   40
      Top             =   2640
      Width           =   11595
      Begin VB.CommandButton cmdGo_A 
         Caption         =   "ไปยังเอกสาร"
         Height          =   300
         Left            =   10260
         TabIndex        =   18
         Top             =   3540
         Width           =   1215
      End
      Begin VB.CommandButton cmdGo_B 
         Caption         =   "ไปยังเอกสาร"
         Height          =   300
         Left            =   10200
         TabIndex        =   16
         Top             =   180
         Width           =   1215
      End
      Begin EMS.SmartTextBox txtDocNo_B 
         Height          =   315
         Left            =   2310
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   180
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   " "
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
      Begin EMS.SmartTextBox txtServiceCenter_B 
         Height          =   315
         Left            =   7530
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   180
         Width           =   555
         _ExtentX        =   979
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtDohNo_B 
         Height          =   315
         Left            =   8910
         TabIndex        =   60
         TabStop         =   0   'False
         Top             =   180
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtDocNo_A 
         Height          =   315
         Left            =   2310
         TabIndex        =   68
         TabStop         =   0   'False
         Top             =   3540
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   " "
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
      Begin EMS.SmartTextBox txtServiceCenter_A 
         Height          =   315
         Left            =   7500
         TabIndex        =   69
         TabStop         =   0   'False
         Top             =   3540
         Width           =   555
         _ExtentX        =   979
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtDohNo_A 
         Height          =   315
         Left            =   8970
         TabIndex        =   70
         TabStop         =   0   'False
         Top             =   3540
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtYearMonth_B 
         Height          =   315
         Left            =   4710
         TabIndex        =   75
         TabStop         =   0   'False
         Top             =   180
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtYearMonth_A 
         Height          =   315
         Left            =   4710
         TabIndex        =   76
         TabStop         =   0   'False
         Top             =   3540
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin GridEX20.GridEX grdData1 
         Height          =   2715
         Left            =   120
         TabIndex        =   17
         Top             =   750
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   4789
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   8
         Column(1)       =   "frmEMSS352.frx":2F78
         Column(2)       =   "frmEMSS352.frx":309C
         Column(3)       =   "frmEMSS352.frx":31A0
         Column(4)       =   "frmEMSS352.frx":32A4
         Column(5)       =   "frmEMSS352.frx":339C
         Column(6)       =   "frmEMSS352.frx":3498
         Column(7)       =   "frmEMSS352.frx":3598
         Column(8)       =   "frmEMSS352.frx":36A4
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS352.frx":37AC
         FormatStyle(2)  =   "frmEMSS352.frx":388C
         FormatStyle(3)  =   "frmEMSS352.frx":39E8
         FormatStyle(4)  =   "frmEMSS352.frx":3A98
         FormatStyle(5)  =   "frmEMSS352.frx":3B4C
         FormatStyle(6)  =   "frmEMSS352.frx":3C24
         ImageCount      =   0
         PrinterProperties=   "frmEMSS352.frx":3CDC
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิง พ.6-07"
         Height          =   255
         Left            =   1290
         TabIndex        =   74
         Top             =   3540
         Width           =   975
      End
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3750
         TabIndex        =   73
         Top             =   3540
         Width           =   915
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยบริการ"
         Height          =   255
         Left            =   6540
         TabIndex        =   72
         Top             =   3540
         Width           =   915
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รถบริการ"
         Height          =   255
         Left            =   8040
         TabIndex        =   71
         Top             =   3540
         Width           =   885
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "ข้อมูลรายการสรุป"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   64
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "ข้อมูลยอดยกไป"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   63
         Top             =   3540
         Width           =   1455
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "ข้อมูลยอดยกมา"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   62
         Top             =   120
         Width           =   1155
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รถบริการ"
         Height          =   255
         Left            =   7980
         TabIndex        =   61
         Top             =   180
         Width           =   885
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยบริการ"
         Height          =   255
         Left            =   6510
         TabIndex        =   59
         Top             =   180
         Width           =   945
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3750
         TabIndex        =   57
         Top             =   180
         Width           =   915
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิง พ.6-07"
         Height          =   255
         Left            =   1290
         TabIndex        =   56
         Top             =   180
         Width           =   975
      End
   End
   Begin VB.Frame fra3 
      BackColor       =   &H00E8EFE0&
      Height          =   3945
      Left            =   0
      TabIndex        =   42
      Top             =   2640
      Width           =   11655
      Begin GridEX20.GridEX grdData3 
         Height          =   3255
         Left            =   120
         TabIndex        =   34
         Top             =   180
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   5741
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   14
         Column(1)       =   "frmEMSS352.frx":3EB4
         Column(2)       =   "frmEMSS352.frx":3FD8
         Column(3)       =   "frmEMSS352.frx":40E4
         Column(4)       =   "frmEMSS352.frx":4200
         Column(5)       =   "frmEMSS352.frx":431C
         Column(6)       =   "frmEMSS352.frx":4430
         Column(7)       =   "frmEMSS352.frx":452C
         Column(8)       =   "frmEMSS352.frx":4628
         Column(9)       =   "frmEMSS352.frx":472C
         Column(10)      =   "frmEMSS352.frx":482C
         Column(11)      =   "frmEMSS352.frx":492C
         Column(12)      =   "frmEMSS352.frx":4A2C
         Column(13)      =   "frmEMSS352.frx":4B30
         Column(14)      =   "frmEMSS352.frx":4C34
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS352.frx":4D40
         FormatStyle(2)  =   "frmEMSS352.frx":4E20
         FormatStyle(3)  =   "frmEMSS352.frx":4F7C
         FormatStyle(4)  =   "frmEMSS352.frx":502C
         FormatStyle(5)  =   "frmEMSS352.frx":50E0
         FormatStyle(6)  =   "frmEMSS352.frx":51B8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS352.frx":5270
      End
      Begin VB.CommandButton cmdAddP103 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เพิ่มใบสั่งจ่ายน้ำมัน"
         Height          =   300
         Left            =   1890
         TabIndex        =   35
         Top             =   3540
         Width           =   3015
      End
      Begin VB.CommandButton cmdP103 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แสดงรายละเอียดใบสั่งจ่ายน้ำมัน"
         Height          =   300
         Left            =   6540
         TabIndex        =   36
         Top             =   3540
         Width           =   3015
      End
   End
End
Attribute VB_Name = "frmEMSS352"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS352"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "รายละเอียดใบรับ-จ่ายน้ำมัน"

Private Const CONST_FLAG_FOR_JOB_LUBRICATE = "L"  'Flag บริการหล่อลื่น
Private Const CONST_FLAG_FOR_JOB_REPAIR = "R"  'Flag ซ่อมบำรุง
Private Const CONST_FLAG_FOR_JOB_OTHER = "O" 'Flag อื่นๆ
Private Const CONST_FLAG_FOR_JOB_LUBRICATE_NAME = "บริการหล่อลื่น"
Private Const CONST_FLAG_FOR_JOB_REPAIR_NAME = "ซ่อมบำรุง"
Private Const CONST_FLAG_FOR_JOB_OTHER_NAME = "อื่นๆ"

Private Const CONST_DOC_STATUS_CLOSE = "ปิด"
Private Const CONST_DOC_STATUS_OPEN = "ยังไม่ปิด"
Private Const CONST_DOC_STATUS_NULL = ""

Private Const CONST_DOC_STATUS_CUT = "ตัดน้ำมันแล้ว"
Private Const CONST_DOC_STATUS_UNCUT = "ยังไม่ตัดน้ำมัน"

Private Const CONST_DROP_SERVICE = "ยุบหน่วยบริการ"
Private Const CONST_CANCEL_DROP_SERVICE = "ยกเลิกยุบหน่วยบริการ"
Private Const CONST_DETAIL_DROP_SERVICE = "รายละเอียดการยุบ"

Private Const CONST_DOC_TYPE_RETURN = "การคืน"
Private Const CONST_DOC_TYPE_TRANSFER = "การโอน"
Private Const CONST_DOC_TYPE_ADJUST = "การปรับยอดจ่าย"

'***********************************************
Private Const CONST_1_COUNT = 9

Private Const CONST_1_PETROL_GRADE_GROUP = 0
Private Const CONST_1_PETROL_GRADE_CODE = 1
Private Const CONST_1_PETROL_GRADE_DESC = 2
Private Const CONST_1_UNIT_PRICE = 3
Private Const CONST_1_P_QUANTITY = 4
Private Const CONST_1_R_QUANTITY = 5
Private Const CONST_1_SUM_PAY_QUANTITY = 6
Private Const CONST_1_SUM_BALANCE = 7
Private Const CONST_1_PETROL_GRADE_ID = 8

Private mCGridEx1 As CGridEX
Private mCArray1 As CGrdArray
'***********************************************
Private Const CONST_2_COUNT = 20

Private Const CONST_2_PETROL_GRADE_GROUP = 0
Private Const CONST_2_PETROL_GRADE_CODE = 1
Private Const CONST_2_PETROL_GRADE_DESC = 2
Private Const CONST_2_REC_TRANS_DATETIME = 3
Private Const CONST_2_REF_DOC = 4
Private Const CONST_2_UNIT_PRICE = 5
Private Const CONST_2_REC_QUANTITY = 6
Private Const CONST_2_BALANCE_QUANTITY = 7
Private Const CONST_2_UPDATE_USER = 8
Private Const CONST_2_UPDATE_DATE = 9
Private Const CONST_2_PETROL_TRANS_REC_ID = 10
Private Const CONST_2_PETROL_GRADE_ID = 11
Private Const CONST_2_REF_TYPE = 12
Private Const CONST_2_REF_PART_REQ_ID = 13
Private Const CONST_2_PETROL_REQ_ID = 14
Private Const CONST_2_REQ_DOC_NO = 15
Private Const CONST_2_PETROL_TRANSFER_ID = 16
Private Const CONST_2_TRANSFER_DOC_NO = 17
Private Const CONST_2_TRANS_TYPE = 18
Private Const CONST_2_TRANSFER_PETROL_CONTROL_ID = 19

Private mMode2 As Enum_ScrMode
Private mCGridEx2 As CGridEX
Private mCArray2 As CGrdArray
'***********************************************
Private Const CONST_3_COUNT = 17

Private Const CONST_3_UPDATE_STOCK_DATETIME = 0
Private Const CONST_3_RECEIVE_DATE = 1
Private Const CONST_3_DOC_DATE = 2
Private Const CONST_3_DOC_NO = 3
Private Const CONST_3_DOH_NO = 4
Private Const CONST_3_METER = 5
Private Const CONST_3_FLAG_FOR_JOB_NAME = 6
Private Const CONST_3_SERVICE_CODE = 7
Private Const CONST_3_DOC_STATUS_NAME = 8
Private Const CONST_3_RECEIVE_NAME = 9
Private Const CONST_3_CREATE_USER = 10
Private Const CONST_3_CREATE_DATETIME = 11
Private Const CONST_3_UPDATE_USER = 12
Private Const CONST_3_UPDATE_DATETIME = 13
Private Const CONST_3_PETROL_REQUEST_ID = 14
Private Const CONST_3_FLAG_FOR_JOB = 15
Private Const CONST_3_DOC_STATUS = 16

Private mCGridEx3 As CGridEX
Private mCArray3 As CGrdArray
'***********************************************
Private Const CONST_4_COUNT = 11

Private Const CONST_4_REC_TRANS_DATETIME = 0
Private Const CONST_4_REF_DOC_RECEIVE = 1
Private Const CONST_4_UNIT_PRICE = 2
Private Const CONST_4_REC_QUANTITY = 3
Private Const CONST_4_SUM_BALANCE = 4
Private Const CONST_4_PAY_QUANTITY = 5
Private Const CONST_4_PAY_TRANS_DATETIME = 6
Private Const CONST_4_DOC_NO = 7
Private Const CONST_4_DOH_NO = 8
Private Const CONST_4_PETROL_TRANS_REC_ID = 9
Private Const CONST_4_TRANS_TYPE = 10

Private mCGridEx4 As CGridEX
Private mCArray4 As CGrdArray
'***********************************************
Private Const CONST_5_COUNT = 5

Private Const CONST_5_DOC_DATE = 0
Private Const CONST_5_DOC_NO = 1
Private Const CONST_5_DOC_TYPE = 2
Private Const CONST_5_DOC_STATUS = 3
Private Const CONST_5_REMARK = 4

Private mCGridEx5 As CGridEX
Private mCArray5 As CGrdArray
'***********************************************
Private mRefresh As Boolean 'Refresh after add data in TAB2
Private mRecordCount As Long
Private mMode As Enum_ScrMode
Private mHaveData As Boolean

Private mDocSTATUS As String
Private mDocNO As String
Private mPetrolControlID As String
Private mPetrolControlId_Parent As String
Private mYearMonth As String
Private mServiceType As String
Private mDohIdCar As String
Private mDohNo As String
Private mNotCar As Boolean
Private mDropStatus As Boolean
Private mDropEnabled As Boolean
Private mRefreshDrop As Boolean
Private mP126_Remark As String
Private mP126_DocNo As String
Private mP126_DocDate As String
Private mUpdateUser As String
Private mUpdateDatetime As String

Private mPetrolGradeID As String
Private mPetrolGradeId2 As String
Private mRefPartReqId As String
Private mAlreadyLoad As Boolean
Private mSetFocusTxtDocNo As Boolean
Private mHeaderCaption As String
Private mStatus As String

Private mRefreshMode As Boolean
Private mScreenNo As String
Private bFromMenu As Boolean
Private mWarning As Boolean

'###############################################
'##                                              Property                                                   ##
'###############################################
Public Property Let SetIsWarning(pData As Boolean)
    mWarning = pData
End Property

Public Property Let SetFromMenu(pData As Boolean)
   bFromMenu = pData
End Property

Public Property Let HeaderCaption(pStr As String)
   mHeaderCaption = pStr
End Property

Public Property Let letRefreshMode(pBln As Boolean)
   mRefreshMode = pBln
End Property

Public Property Let RefreshDrop(pBln As Boolean)
   mRefreshDrop = pBln
End Property

Public Property Get P126_DocDate() As String
   P126_DocDate = mP126_DocDate
End Property

Public Property Get P126_DocNo() As String
   P126_DocNo = mP126_DocNo
End Property

Public Property Get P126_Remark() As String
   P126_Remark = mP126_Remark
End Property

Public Property Get P126_UpdateDate() As String
   P126_UpdateDate = mUpdateDatetime
End Property

Public Property Get P126_UpdateUser() As String
   P126_UpdateUser = mUpdateUser
End Property

Public Property Let DohIdCar(pDohIdCar As String)
   mDohIdCar = pDohIdCar
End Property

Public Property Let ServiceType(pServiceType As String)
   mServiceType = pServiceType
End Property

Public Property Let LetYearMonth(pYearMonth As String)
   mYearMonth = pYearMonth
End Property

Public Property Let PetrolControlID(pPetrolControlID As String)
   mPetrolControlID = pPetrolControlID
End Property

Public Property Let DocNo(pDocNo As String)
   mDocNO = pDocNo
End Property

Public Property Let DohNo(pDohno As String)
   mDohNo = pDohno
End Property

Public Property Let HaveData(pBln As Boolean)
   mHaveData = pBln
End Property

Private Sub cmdAdjustPetro_Click()
On Error GoTo ErrHandle

   Dim frm As frmEMSS398
   Set frm = New frmEMSS398
   
   frm.PetrolControlID = mPetrolControlID
   frm.ServiceType = mServiceType
   frm.DohID = mDohIdCar
   frm.DohNo = mDohNo
   frm.YearMonth = mYearMonth
   frm.InitScreenMode = Add
   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdjustPetro_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   
   If mSetFocusTxtDocNo Then
      mSetFocusTxtDocNo = False
      txtDocNo.SetFocus
   End If
   
   If mRefreshMode Then
      mRefreshMode = False
      Call RefreshMode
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
   
   Dim lngMonth As String
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdDropUnit.tag = "CLOSE-UNIT"
   cmdServiceUnit.tag = "DISPLAY-CLOSE-UNIT"
   cmdCancelDropUnit.tag = "CANCEL-CLOSE-UNIT"
   cmdAddP103.tag = "ADD-REQ"
   cmdP103.tag = "VIEW-REQ"
   
   cmdAdd2.tag = "ADD-REC"
   cmdEdit2.tag = "EDIT-REC"
   cmdDelete2.tag = "DEL-REC"
   cmdPetrolReq.tag = "REC_PETROL_BY_PAY"
   cmdPetrolTransfer.tag = "REC_PETROL_BY_TRANS"
   cmdShowDetail.tag = "VIEW_PETROL_REC"
   cmdAddPetrolTransfer.tag = "ADD_PETROL_TRANS"
   cmdAddPetrolReturn.tag = "ADD_PETROL_RETURN"
   cmdAdjustPetro.tag = "ADD_PETROL_ADJUST"
   cmdPetrolDetail.tag = "VIEW_PETROL"
   cmdSearchPetrolTransfer.tag = "SEARCH_PETROL"
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me)
   Call SETUI
   Call InitGrid1
   Call InitGrid2
   Call InitGrid3
   Call InitGrid4
   Call InitGrid5
   
   mMode = Initial
   mMode2 = Initial
   
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call SetLocalMode2
   
   fraHeader.Caption = mHeaderCaption
   If Len(mPetrolControlID) = 0 Then
      mMode = Add
      mMode2 = -1
      mSetFocusTxtDocNo = True
   Else
      If Len(mPetrolControlID) > 0 Then
         If Not GetPetrol("1") Then
            mMode = Initial
            Call SetLocalMode
            Call SetMode(Me, mMode)
            mMode2 = Initial
            Call SetLocalMode2
            cmdP103.Enabled = False
            GoTo BEFORE_EXIT
         End If
         If mCArray2.ItemCount > 0 Then
            mMode2 = Ready
         Else
            mMode2 = Initial
         End If
         mMode = Ready
      Else
         mMode2 = Initial
         mMode = Initial
      End If
   End If
      
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call SetLocalMode2
   
   If mCArray3.ItemCount > 0 Then
      cmdP103.Enabled = cBoolTag(cmdP103.tag)
   Else
      cmdP103.Enabled = False
   End If
   Call FillData3
   
   If mPetrolControlID <> "" Then
      Call ListReturnTransfer
   Else
      cmdPetrolDetail.Enabled = False
      cmdSearchPetrolTransfer.Enabled = False
   End If

BEFORE_EXIT:
   mAlreadyLoad = True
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
On Error GoTo ErrHandle

   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS352 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Dim lngMonth As Long
   Dim lngYear As Long
   
   If mMode = Ready Then
      lngMonth = Val(Right$(mYearMonth, 2))
      lngYear = Val(Left$(mYearMonth, 4))
      If lngMonth = 12 Then
         lngMonth = 1
         lngYear = lngYear + 1
      Else
         lngMonth = lngMonth + 1
      End If
      If lngMonth - 1 >= 0 Then
         cboMonth.listindex = lngMonth - 1
      End If
      txtYear.Text = CStr(lngYear)
   End If
   
   If Not GetPetrol("3") Then   'Get Last Name
      cboServiceName1.Text = ""
      cboServiceName2.Text = ""
      cboServiceName3.Text = ""
      cboServiceBossName.Text = ""
   End If
   
   mMode = Add
   mMode2 = -1
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call SetLocalMode2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddP103_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmEMSS353.DocNo = ""
   frmEMSS353.HeaderCaption = fraHeader.Caption
   frmEMSS353.LetYearMonth = mYearMonth
   frmEMSS353.PetrolControlID = mPetrolControlID
   frmEMSS353.ServiceType = mServiceType
   frmEMSS353.DohIdCar = mDohIdCar
   frmEMSS353.ScreenOption = "L"
   Call Openform_Child(frmEMSS353, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddP103_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDropUnit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmEMSS352d.PetrolControlID = mPetrolControlID
   frmEMSS352d.Add_P126 = True
   frmEMSS352d.show vbModal
   If mRefreshDrop Then
      If Not GetPetrol("1") Then
         mMode = Initial
         Call SetLocalMode
         Call SetMode(Me, mMode)
         mMode2 = Initial
         Call SetLocalMode2
         cmdP103.Enabled = False
         GoTo BEFORE_EXIT
      End If
      Call ListReturnTransfer
      Call RefreshMode
      mRefreshDrop = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDropUnit_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, ""), vbDefaultButton2 + vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not DeletePetrol Then
      GoTo BEFORE_EXIT
   End If

   mDocNO = ""
   txtDocNo.Text = ""
   mMode = Initial
   mMode2 = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call SetLocalMode2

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

Private Sub cmdDelete2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim lngRow  As Long

   If MsgBox(GetMsg(Delete_Data_Confirm, "การรับน้ำมัน"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_EXCLAMATION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeletePetrolTransRec Then
      GoTo BEFORE_EXIT
   End If
   
   lngRow = grdData2.row - 1
   
   If Not GetPetrolTransRec Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRow > 0 Then
      grdData2.row = lngRow
   End If
   
   mRefresh = True
   If mCArray2.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrolReq_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS365
   Set frm = New frmEMSS365
   frm.ServiceType = mServiceType
   frm.PetrolControlID = mPetrolControlID
   frm.Status = "C"
   frm.CarID = mDohIdCar
   
   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrolTransfer_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS369
   Set frm = New frmEMSS369
   
   frm.ServiceOptionEx = True
   frm.PetrolControlID = mPetrolControlID
   frm.ServiceType = mServiceType
   frm.DohID = mDohIdCar
   frm.DohNo = mDohNo
   frm.YearMonth = mYearMonth
   Call Openform_Child(frm, , True)
   

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolTransfer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAddPetrolTransfer_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS369
   Set frm = New frmEMSS369
   
   frm.PetrolControlID = mPetrolControlID
   frm.ServiceType = mServiceType
   frm.DohID = mDohIdCar
   frm.DohNo = mDohNo
   frm.YearMonth = mYearMonth
   frm.InitScreenMode = Add
   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddPetrolTransfer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddPetrolReturn_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS366
   Set frm = New frmEMSS366
   
   frm.PetrolControlID = mPetrolControlID
   frm.InitScreenMode = Add
   frm.YearMonth = mYearMonth
   Call Openform_Child(frm)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddPetrolReturn_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrolDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If grdData5.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mCArray5(grdData5.row, CONST_5_DOC_TYPE)
      Case CONST_DOC_TYPE_RETURN
         Dim frmReturn As frmEMSS366
         Set frmReturn = New frmEMSS366
         
         frmReturn.PetrolControlID = mPetrolControlID
         frmReturn.DocNo = mCArray5(grdData5.row, CONST_5_DOC_NO)
         frmReturn.ShowDetail = True
         frmReturn.YearMonth = mYearMonth
        Call Openform_Child(frmReturn)
         
      Case CONST_DOC_TYPE_TRANSFER
         Dim frmTransfer As frmEMSS369
         Set frmTransfer = New frmEMSS369
         
         frmTransfer.PetrolControlID = mPetrolControlID
         frmTransfer.YearMonth = mYearMonth
         frmTransfer.DohID = mDohIdCar
         frmTransfer.DohNo = mDohNo
         frmTransfer.DocNo = mCArray5(grdData5.row, CONST_5_DOC_NO)
         frmTransfer.ShowDetail = True
         Call Openform_Child(frmTransfer)
      
      Case CONST_DOC_TYPE_ADJUST
         Dim frmAdj As frmEMSS398
         Set frmAdj = New frmEMSS398
         
         frmAdj.PetrolControlID = mPetrolControlID
         frmAdj.YearMonth = mYearMonth
         frmAdj.DohID = mDohIdCar
         frmAdj.DohNo = mDohNo
         frmAdj.DocNo = mCArray5(grdData5.row, CONST_5_DOC_NO)
         frmAdj.ShowDetail = True
         Call Openform_Child(frmAdj)
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchPetrolTransfer_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If grdData5.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mCArray5(grdData5.row, CONST_5_DOC_TYPE)
      Case CONST_DOC_TYPE_RETURN
         Dim frmReturn As frmEMSS372
         Set frmReturn = New frmEMSS372
         
        Call Openform_Child(frmReturn)
         
      Case CONST_DOC_TYPE_TRANSFER
         Dim frmTransfer As frmEMSS371
         Set frmTransfer = New frmEMSS371
         
         frmTransfer.PetrolControlID = mPetrolControlID
         Call Openform_Child(frmTransfer)
      
      Case CONST_DOC_TYPE_ADJUST
      
         Dim frmAdj As frmEMSS399
         Set frmAdj = New frmEMSS399
      
         frmAdj.PetrolControlID = mPetrolControlID
         Call Openform_Child(frmAdj)
      
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchPetrolTransfer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDocDate)
   With mskDocDate
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectPetrol Then
      GoTo BEFORE_EXIT
   End If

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

Private Sub cmdGo_A_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not GetPetrol("2", Trim$(txtDocNo_A.Text)) Then
      mMode = Initial
      Call SetLocalMode
      Call SetMode(Me, mMode)
      mMode2 = Initial
      Call SetLocalMode2
      cmdP103.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
'   mMode = Ready
'   Call SetMode(Me, mMode)
'   Call SetLocalMode
'
'   If mCArray2.ItemCount > 0 Then
'      mMode2 = Ready
'   Else
'      mMode2 = Initial
'   End If
'   Call SetLocalMode2
'
'   If mCArray3.ItemCount > 0 Then
'      cmdP103.Enabled = cBoolTag(cmdP103.Tag)
'   Else
'      cmdP103.Enabled = False
'   End If
   Call ListReturnTransfer
   Call RefreshMode
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGo_A_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdGo_B_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not GetPetrol("2", Trim$(txtDocNo_B.Text)) Then
      mMode = Initial
      Call SetLocalMode
      Call SetMode(Me, mMode)
      mMode2 = Initial
      Call SetLocalMode2
      cmdP103.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
'   mMode = Ready
'   Call SetMode(Me, mMode)
'   Call SetLocalMode
'
'   If mCArray2.ItemCount > 0 Then
'      mMode2 = Ready
'   Else
'      mMode2 = Initial
'   End If
'   Call SetLocalMode2
'
'   If mCArray3.ItemCount > 0 Then
'      cmdP103.Enabled = cBoolTag(cmdP103.Tag)
'   Else
'      cmdP103.Enabled = False
'   End If
   Call ListReturnTransfer
   Call RefreshMode
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGo_B_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOilPayEdit_Click()
On Error GoTo ErrHandle

   frmEMSS352b.show vbModal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOilPayEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP103_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SelectP103

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP103_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectP103()
On Error GoTo ErrHandle

   Dim strDocNo As String
   
   If grdData3.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   strDocNo = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_3_DOC_NO)
   
   frmEMSS353.HeaderCaption = fraHeader.Caption
   frmEMSS353.LetYearMonth = mYearMonth
   frmEMSS353.PetrolControlID = mPetrolControlID
   frmEMSS353.ServiceType = mServiceType
   frmEMSS353.DocNo = strDocNo
   frmEMSS353.DohIdCar = mDohIdCar
   Call Openform_Child(frmEMSS353, , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectP103")
   err.Raise gErrhandler.LastErrNo, "SelectP103", gErrhandler.LastErrMsg
End Sub

Private Sub cmdP104_Click()
On Error GoTo ErrHandle

   If Not SelectDOC Then
      GoTo BEFORE_EXIT
   End If
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdP104_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrolGrade_Click()
On Error GoTo ErrHandle

   Call SelectPetrolGrade

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolGrade_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrolGrade2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectPetrolGrade2 Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolGrade2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long

   If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectPetrol Then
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

Private Sub cmdServiceBossDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskServiceBossDate)
   With mskServiceBossDate
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdServiceBossDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdServiceUnit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   frmEMSS352d.PetrolControlID = mPetrolControlID
   frmEMSS352d.Add_P126 = False
   frmEMSS352d.show vbModal
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdServiceUnit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDropUnit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MsgBox("ยืนยันการ" & CONST_CANCEL_DROP_SERVICE, vbDefaultButton2 + vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelClosePetrol Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPetrol("1") Then
      mMode = Initial
      Call SetLocalMode
      Call SetMode(Me, mMode)
      mMode2 = Initial
      Call SetLocalMode2
      cmdP103.Enabled = False
      GoTo BEFORE_EXIT
   End If
   Call ListReturnTransfer
   Call RefreshMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDropUnit_Click")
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

'   If mMode = Add Then
'      mDocNo = ""
'      txtDocNo.Text = ""
'      mMode = Initial
'      'mMode2 = Initial '10/06/2547
'      mMode2 = -1

'   Else
      txtDocNo.Text = mDocNO
      
      If Len(mPetrolControlID) <> 0 Then
         If Not GetPetrol("1") Then
            mMode = Initial
            mMode2 = Initial
         Else
            mMode = Ready
            If mCArray2.ItemCount > 0 Then
               mMode2 = Ready
            Else
               mMode2 = Initial
            End If
         End If
      Else
         mMode = Initial
         mMode2 = Initial
      End If
'   End If

   Call SetLocalMode2
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   If mCArray3.ItemCount > 0 Then
      cmdP103.Enabled = cBoolTag(cmdP103.tag)
   Else
      cmdP103.Enabled = False
   End If
   Call FillData3
   
   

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

   mMode = Edit
   mMode2 = -1
   Call SetLocalMode
   Call SetMode(Me, mMode)
   Call SetLocalMode2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call frmEMSS351.ListPetrolStock
   Call frmEMSS351.FillData

BEFORE_EXIT:
   Unload Me
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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

   If Not VAlidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If mMode = Add Then
      If Not InsertPetrol Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mMode = Edit Then
      If Not UpdatePetrol Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetPetrol("2") Then
      mMode = Initial
      Call SetLocalMode
      Call SetMode(Me, mMode)
      mMode2 = Initial
      Call SetLocalMode2
      cmdP103.Enabled = False
      GoTo BEFORE_EXIT
   End If

   Call ListReturnTransfer
   Call RefreshMode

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

Private Sub cmdAdd2_Click()
On Error GoTo ErrHandle

   mMode = -1
   mMode2 = Add
   Call SetLocalMode
   Call SetLocalMode2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel2_Click()
On Error GoTo ErrHandle

   mMode = Ready
   Call SetMode(Me, mMode)
   Call SetLocalMode

   If mCArray2.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2
   
   Call FillData2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim strID As String
   Dim lngRow As Long

   If Not ValidateData2 Then
      GoTo BEFORE_EXIT
   End If

   If Not UpdatePetrolTransRec Then
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   Call RefreshGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim strCode As String
   Dim lngRow As Long

   If mMode2 <> Add Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateData2 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not InsertPetrolTransRec Then
      GoTo BEFORE_EXIT
   End If
   
   strCode = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_PETROL_GRADE_CODE)
   lngRow = mCArray2.FindItem(CONST_2_PETROL_GRADE_CODE, strCode)
                  
   mLock.UnlockUI
   Call RefreshGrid
   
'   mMode = -1
   mMode2 = Add
'   Call SetLocalMode
   Call SetLocalMode2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillData2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData5_SelectionChange()
On Error GoTo ErrHandle

   If grdData5.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mCArray5(grdData5.row, CONST_5_DOC_TYPE)
      Case CONST_DOC_TYPE_RETURN
         cmdSearchPetrolTransfer.Caption = "สืบค้นการคืน-รับคืน"
         
      Case CONST_DOC_TYPE_TRANSFER
         cmdSearchPetrolTransfer.Caption = "สืบค้นการโอน-รับโอน"
         
      Case CONST_DOC_TYPE_ADJUST
         cmdSearchPetrolTransfer.Caption = "สืบค้นการปรับยอดจ่าย"
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData5_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   If mMode = Ready Then
      mPetrolControlID = ""
      mMode = Initial
      Call SetMode(Me, mMode)
      Call SetLocalMode
   End If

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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not (mMode = Initial Or mMode = Ready) Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = Trim$(txtDocNo.Text)
   If Len(txtDocNo.Text) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdDocNo.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPetrol("2") Then
      mMode = Initial
      Call SetLocalMode
      Call SetMode(Me, mMode)
      mMode2 = Initial
      Call SetLocalMode2
      cmdP103.Enabled = False
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   mMode = Ready
'   Call SetMode(Me, mMode)
'   Call SetLocalMode
'
'   If mCArray2.ItemCount > 0 Then
'      mMode2 = Ready
'   Else
'      mMode2 = Initial
'   End If
'   Call SetLocalMode2
'
'   If mCArray3.ItemCount > 0 Then
'      cmdP103.Enabled = cBoolTag(cmdP103.Tag)
'   Else
'      cmdP103.Enabled = False
'   End If
   Call ListReturnTransfer
   Call RefreshMode
   
   Me.Enabled = True
   If txtDocNo.Enabled Then
      Call SetHighLightTextBox(txtDocNo)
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

Private Sub txtPetrolGradeCode_Change()
On Error GoTo ErrHandle

   mPetrolGradeID = ""
   txtPetrolGradeDesc.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPetrolGradeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPetrolGradeCode.Text)) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPetrolGrade Then
      Me.Enabled = True
      If txtPetrolGradeCode.Enabled Then
         txtPetrolGradeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   Call SetHighLightTextBox(txtPetrolGradeCode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode2_Change()
On Error GoTo ErrHandle

   mPetrolGradeId2 = ""
   txtPetrolGradeDesc2.Text = ""
   txtUnitShortName2.Text = ""
   mCArray4.Clear
   mCGridEx4.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode2_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPetrolGradeCode2)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode2_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPetrolGradeCode2.Text)) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPetrolGrade(2) Then
      Me.Enabled = True
      If txtPetrolGradeCode2.Enabled Then
         txtPetrolGradeCode2.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ListPetrolTransPay Then
      Me.Enabled = True
      If txtPetrolGradeCode2.Enabled Then
         txtPetrolGradeCode2.SetFocus
      End If
      Call SetHighLightTextBox(txtPetrolGradeCode2)
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   Call SetHighLightTextBox(txtPetrolGradeCode2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode2_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRecNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRecNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtRecQuantity_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

'   KeyAscii = FloatKey(KeyAscii, txtRecQuantity.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecQuantity_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRecQuantity_LostFocus()
On Error GoTo ErrHandle

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecQuantity_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitPrice_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtUnitPrice)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitPrice_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtUnitPrice.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitPrice_KeyPress")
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SelectPetrolGrade()
On Error GoTo ErrHandle

   Dim strCode As String
   Dim strDesc As String
   Dim frm As frmEMSS_307
   
   Set frm = New frmEMSS_307
   
   frm.Status = "Y"
   frm.show vbModal
   If frm.Selected Then
      txtPetrolGradeCode.Text = frm.PetrolGradeCode
      mPetrolGradeID = frm.PetrolGradeID
      txtPetrolGradeDesc.Text = frm.PetrolGradeDesc
      txtGroup.Text = frm.PetrolGradeGroup
   End If
   Unload frm
   
   Me.Enabled = True
   If txtPetrolGradeCode.Enabled Then
      txtPetrolGradeCode.SetFocus
   End If

BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolGrade", gErrhandler.LastErrMsg
End Sub

Private Function SelectDOC() As Boolean
On Error GoTo ErrHandle

   frmEMSS333s.show vbModal
   If frmEMSS333s.gConfirm Then
      txtRefDocNo.Text = frmEMSS333s.DOC_NO
      mRefPartReqId = frmEMSS333s.PartReqId
   End If
   Unload frmEMSS333s

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   err.Raise gErrhandler.LastErrNo, "SelectDOC", gErrhandler.LastErrMsg
End Function

Private Function SelectPetrol() As Boolean
On Error GoTo ErrHandle
   
   Dim blnSelect As Boolean
   Dim strDocNo As String
   
   SelectPetrol = False
   
   frmEMSS352s.ServiceType = mServiceType
   frmEMSS352s.show vbModal
   With frmEMSS352s
      blnSelect = .Selected
      strDocNo = .DocNo
   End With
   Unload frmEMSS352s
   
   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If
      
   txtDocNo.Text = strDocNo
   If Not GetPetrol("2") Then
      mMode = Initial
      Call SetLocalMode
      Call SetMode(Me, mMode)
      mMode2 = Initial
      Call SetLocalMode2
      cmdP103.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
'   mMode = Ready
'   Call SetLocalMode
'   Call SetMode(Me, mMode)
'
'   If mCArray2.ItemCount > 0 Then
'      mMode2 = Ready
'   Else
'      mMode2 = Initial
'   End If
'   Call SetLocalMode2
'
'   If mCArray3.ItemCount > 0 Then
'      cmdP103.Enabled = cBoolTag(cmdP103.Tag)
'   Else
'      cmdP103.Enabled = False
'   End If
   Call ListReturnTransfer
   Call RefreshMode
   
   SelectPetrol = True
   
BEFORE_EXIT:

   Me.Enabled = True
   If txtDocNo.Enabled Then
      txtDocNo.SetFocus
   End If
      
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrol")
   err.Raise gErrhandler.LastErrNo, "SelectPetrol", gErrhandler.LastErrMsg
End Function

Private Function SelectPetrolGrade2() As Boolean
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strDesc As String
   Dim blnSelect As Boolean
   Dim strUnitShortName As String
   Dim strGroup As String

   SelectPetrolGrade2 = False

   frmEMSS_307.show vbModal
      blnSelect = frmEMSS_307.Selected
      strCode = frmEMSS_307.PetrolGradeCode
      strID = frmEMSS_307.PetrolGradeID
      strDesc = frmEMSS_307.PetrolGradeDesc
      strUnitShortName = frmEMSS_307.UnitShortName
      strGroup = frmEMSS_307.PetrolGradeGroup
   Unload frmEMSS_307
   
   If blnSelect Then
      txtPetrolGradeCode2.Text = strCode
      mPetrolGradeId2 = strID
      txtPetrolGradeDesc2.Text = strDesc
      txtUnitShortName2.Text = strUnitShortName
      txtGroup2.Text = strGroup
      
      If Not ListPetrolTransPay Then
         GoTo BEFORE_EXIT
      End If
   End If

   SelectPetrolGrade2 = True

BEFORE_EXIT:

   Me.Enabled = True
   If txtPetrolGradeCode2.Enabled Then
      txtPetrolGradeCode2.SetFocus
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolGrade2")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolGrade2", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF304
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mPetrolControlID, "PETROL_CONTROL_ID")
   Call clsReport.AddParam(Trim$(txtDocNo.Text), "DOC_NO")
   
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Function CancelClosePetrol() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strDate As String

   CancelClosePetrol = False

   strServiceName = "E3_CancelClosePetrol"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   CancelClosePetrol = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelClosePetrol")
   err.Raise gErrhandler.LastErrNo, "CancelClosePetrol", gErrhandler.LastErrMsg
End Function

Public Sub RefreshMode()
On Error GoTo ErrHandle

   mMode = Ready
   Call SetLocalMode
   Call SetMode(Me, mMode)
   
   If mCArray2.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2
   
   If mCArray3.ItemCount > 0 Then
      cmdP103.Enabled = cBoolTag(cmdP103.tag)
   Else
      cmdP103.Enabled = False
   End If
   Call FillData3
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshMode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function InsertPetrol() As Boolean
On Error GoTo ErrHandle

   InsertPetrol = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim strYearMonth As String
   Dim strDohIdCar As String

   InsertPetrol = False
   
   strServiceName = "E3_InsPetrol"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   strYearMonth = Trim$(txtYear.Text) & Format$(cboMonth.listindex + 1, "00")
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", strYearMonth) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", mServiceType) Then
      GoTo BEFORE_EXIT
   End If
   If mServiceType = SEVICE_TYPE_CAR_FLAG Then
      strDohIdCar = mDohIdCar
   Else
      strDohIdCar = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID_CAR", strDohIdCar) Then
         GoTo BEFORE_EXIT
      End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_NAME1", Trim$(cboServiceName1.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_NAME2", Trim$(cboServiceName2.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_NAME3", Trim$(cboServiceName3.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_BOSS_NAME", Trim$(cboServiceBossName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_BOSS_DATE", DateDMY2YMD(mskServiceBossDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertPetrol = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrol")
   err.Raise gErrhandler.LastErrNo, "InsertPetrol", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrol() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strYearMonth As String

   UpdatePetrol = False
   
   strServiceName = "E3_UpdPetrol"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   strYearMonth = Trim$(txtYear.Text) & Format$(cboMonth.listindex + 1, "00")
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", strYearMonth) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   'If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", mServiceType) Then
   '   GoTo BEFORE_EXIT
   'End If
   'If Not SASDAddVar(gSASc, lngSin, "DOH_ID_CAR", mDohIdCar) Then
   '   GoTo BEFORE_EXIT
   'End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_NAME1", Trim$(cboServiceName1.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_NAME2", Trim$(cboServiceName2.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_NAME3", Trim$(cboServiceName3.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_BOSS_NAME", Trim$(cboServiceBossName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_BOSS_DATE", DateDMY2YMD(mskServiceBossDate.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePetrol = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrol")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrol", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrol() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeletePetrol = False
   
   strServiceName = "E3_DelPetrol"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrol = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrol")
   err.Raise gErrhandler.LastErrNo, "DeletePetrol", gErrhandler.LastErrMsg
End Function



Private Function DeletePetrolTransRecByTrans() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeletePetrolTransRecByTrans = False
   
   strServiceName = "E3_DelPetrolTransRecByTrans"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANSFER_ID", mCArray2(grdData2.row, CONST_2_PETROL_TRANSFER_ID)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolTransRecByTrans = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolTransRecByTrans")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolTransRecByTrans", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolTransRec() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData2() As String

   GetPetrolTransRec = False
   
   strServiceName = "E3_GetPetrolTransRec"
   
   mCArray2.Clear
   mCGridEx2.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If

   ReDim pData2(CONST_2_COUNT) As String

   lngRecordCount = Val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT"))
   For i = 1 To lngRecordCount
      
      lngRow = i - 1
      
      pData2(CONST_2_PETROL_GRADE_GROUP) = SASDGetValue_Array(gSASc, lngSout, "GROUP_NAME_T2", lngRow)
      pData2(CONST_2_PETROL_GRADE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE", lngRow)
      pData2(CONST_2_PETROL_GRADE_DESC) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_DESC", lngRow)
      pData2(CONST_2_REC_TRANS_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "REC_TRANS_DATETIME", lngRow), True)
      pData2(CONST_2_REF_TYPE) = SASDGetValue_Array(gSASc, lngSout, "REF_TYPE", lngRow)
      pData2(CONST_2_REF_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "REF_PART_REQ_ID", lngRow)
      pData2(CONST_2_REF_DOC) = SASDGetValue_Array(gSASc, lngSout, "REF_DOC", lngRow)
      pData2(CONST_2_UNIT_PRICE) = Format$(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE", lngRow), "#,##0.00")
      pData2(CONST_2_REC_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "REC_QUANTITY", lngRow))
      pData2(CONST_2_BALANCE_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "LEFT_QUANTITY", lngRow))
      pData2(CONST_2_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      'pData2(CONST_2_UPDATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATE", lngRow))
      pData2(CONST_2_UPDATE_DATE) = Right$(SASDGetValue_Array(gSASc, lngSout, "REC_TRANS_DATETIME", lngRow), 8)
      pData2(CONST_2_PETROL_TRANS_REC_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_TRANS_REC_ID", lngRow)
      pData2(CONST_2_PETROL_GRADE_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_ID", lngRow)
      pData2(CONST_2_REQ_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "REQ_DOC_NO", lngRow)
      pData2(CONST_2_TRANSFER_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "TRANSFER_DOC_NO", lngRow)
      
      If Not mCArray2.Add(pData2) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx2.Rebind

   GetPetrolTransRec = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolTransRec")
   err.Raise gErrhandler.LastErrNo, "GetPetrolTransRec", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolTransRec() As Boolean
On Error GoTo ErrHandle

   InsertPetrolTransRec = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim i As Long
   Dim strPetrolGradeId As String
   Dim strPetrolControlId As String
   Dim strRefPartReqId As String
   Dim strRefType As String
   Dim strRecNo As String

   InsertPetrolTransRec = False
   
   strServiceName = "E3_InsPetrolTransRec"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", mPetrolGradeID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_QUANTITY", Format_Number(Trim$(txtRecQuantity.Text), 1, False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "UNIT_PRICE", Format$(txtUnitPrice.Text, "0.00")) Then
      GoTo BEFORE_EXIT
   End If
   If optP104.value Then
      strRefType = "P"
      strRefPartReqId = mRefPartReqId
      strRecNo = Trim$(txtRefDocNo.Text)
   Else
      strRefType = "O"
      strRefPartReqId = ""
      strRecNo = Trim$(txtRecNo.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "REF_TYPE", IIf(optP104.value, "P", "O")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REF_PART_REQ_ID", strRefPartReqId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REF_DOC_RECEIVE", strRecNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout, lngRetCode) Then
      If lngRetCode = RET_DUPLICATE_DATA Then
         Me.Enabled = True
         If txtPetrolGradeCode.Enabled Then
            txtPetrolGradeCode.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertPetrolTransRec = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolTransRec")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolTransRec", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrolTransRec() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strID As String
   Dim strRefType As String
   Dim strRefPartReqId As String
   Dim strRecNo As String

   UpdatePetrolTransRec = False
   
   strServiceName = "E3_UpdPetrolTransRec"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   strID = mCArray2(grdData2.RowIndex(grdData2.row), CONST_2_PETROL_TRANS_REC_ID)
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANS_REC_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", mPetrolGradeID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_QUANTITY", Format_Number(Trim$(txtRecQuantity.Text), 1, False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "UNIT_PRICE", Format_Number(Trim$(txtUnitPrice.Text), 2, False)) Then
      GoTo BEFORE_EXIT
   End If
   If optP104.value Then
      strRefType = "P"
      strRefPartReqId = mRefPartReqId
      strRecNo = Trim$(txtRefDocNo.Text)
   Else
      strRefType = "O"
      strRefPartReqId = ""
      strRecNo = Trim$(txtRecNo.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "REF_TYPE", IIf(optP104.value, "P", "O")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REF_PART_REQ_ID", strRefPartReqId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REF_DOC_RECEIVE", strRecNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePetrolTransRec = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolTransRec")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolTransRec", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolTransRec() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   Dim strID As String
   
   DeletePetrolTransRec = False
   
   strServiceName = "E3_DelPetrolTransRec"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   strID = mCArray2(grdData2.RowIndex(grdData2.row), CONST_2_PETROL_TRANS_REC_ID)
   If Not SASDAddVar(gSASc, lngSin, "PETROL_TRANS_REC_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolTransRec = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolTransRec")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolTransRec", gErrhandler.LastErrMsg
End Function

Private Function ListReturnTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim cls As clsPipeData

   ListReturnTransfer = False
   
   strServiceName = "E3_LstReturnTransfer"
   
   mCArray5.Clear
   mCGridEx5.Rebind
   
   If Len(mPetrolControlID) = 0 Then
      GoTo BEFORE_EXIT
   End If

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      cmdPetrolDetail.Enabled = False
      cmdSearchPetrolTransfer.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = Val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = Val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_5_COUNT - 1) As String
   
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_5_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(CONST_5_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_5_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_5_DOC_TYPE, "DOC_TYPE")
      Call .SetValue(CONST_5_DOC_STATUS, "DOC_STATUS")
      Call .SetValue(CONST_5_REMARK, "REMARK")
      
      mCArray5.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_5_DOC_DATE) = ThaiDate(.GetValue(CONST_5_DOC_DATE))
         pData(CONST_5_DOC_NO) = .GetValue(CONST_5_DOC_NO)
         pData(CONST_5_DOC_TYPE) = .GetValue(CONST_5_DOC_TYPE)
         pData(CONST_5_DOC_STATUS) = .GetValue(CONST_5_DOC_STATUS)
         pData(CONST_5_REMARK) = .GetValue(CONST_5_REMARK)
         
         If Not mCArray5.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   
   End With
   
   mCGridEx5.Rebind
   
   If mCArray5.ItemCount > 0 Then
      cmdPetrolDetail.Enabled = cBoolTag(cmdPetrolDetail.tag)
      cmdSearchPetrolTransfer.Enabled = cBoolTag(cmdSearchPetrolTransfer.tag)
   Else
      cmdPetrolDetail.Enabled = False
      cmdSearchPetrolTransfer.Enabled = False
   End If
   
   ListReturnTransfer = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListReturnTransfer")
   err.Raise gErrhandler.LastErrNo, "ListReturnTransfer", gErrhandler.LastErrMsg
End Function

Public Function ListPetrolTransPay() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData4() As String
   Dim strLastPetrolTranRecID As String

   ListPetrolTransPay = False
   
   strServiceName = "E3_LstPetrolTransPay"
   
   mCArray4.Clear
   mCGridEx4.Rebind
   
   If Len(mPetrolGradeId2) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", mPetrolGradeId2) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, , , False, "การรับน้ำมัน") Then
      GoTo BEFORE_EXIT
   End If

   ReDim pData4(CONST_4_COUNT) As String

   lngRecordCount = Val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   strLastPetrolTranRecID = ""
   For i = 1 To lngRecordCount
      
      lngRow = i - 1
      
      pData4(CONST_4_PETROL_TRANS_REC_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_TRANS_REC_ID", lngRow)
      If strLastPetrolTranRecID = pData4(CONST_4_PETROL_TRANS_REC_ID) Then
         pData4(CONST_4_REC_TRANS_DATETIME) = ""
         pData4(CONST_4_REF_DOC_RECEIVE) = ""
         pData4(CONST_4_TRANS_TYPE) = ""
         pData4(CONST_4_UNIT_PRICE) = ""
         pData4(CONST_4_REC_QUANTITY) = ""
         pData4(CONST_4_SUM_BALANCE) = ""
      Else
         pData4(CONST_4_REC_TRANS_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "REC_TRANS_DATETIME", lngRow))
         pData4(CONST_4_REF_DOC_RECEIVE) = SASDGetValue_Array(gSASc, lngSout, "REF_DOC_RECEIVE", lngRow)
         pData4(CONST_4_TRANS_TYPE) = SASDGetValue_Array(gSASc, lngSout, "TRANS_TYPE", lngRow)
         pData4(CONST_4_UNIT_PRICE) = Format$(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE", lngRow), "#,##0.00")
         pData4(CONST_4_REC_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "REC_QUANTITY", lngRow))
         pData4(CONST_4_SUM_BALANCE) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "SUM_BALANCE", lngRow))
      End If
      strLastPetrolTranRecID = pData4(CONST_4_PETROL_TRANS_REC_ID)
      pData4(CONST_4_PAY_TRANS_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "PAY_TRANS_DATETIME", lngRow))
      pData4(CONST_4_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "DOC_NO", lngRow)
      pData4(CONST_4_PAY_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "PAY_QUANTITY", lngRow))
      pData4(CONST_4_DOH_NO) = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
      If Len(pData4(CONST_4_DOH_NO)) > 0 Then
         pData4(CONST_4_DOH_NO) = Format_Machine(pData4(CONST_4_DOH_NO), True)
      Else
         pData4(CONST_4_DOH_NO) = ""
      End If
      
      If Not mCArray4.Add(pData4) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx4.Rebind

   ListPetrolTransPay = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolTransPay")
   err.Raise gErrhandler.LastErrNo, "ListPetrolTransPay", gErrhandler.LastErrMsg
End Function

Private Sub SETUI()
On Error GoTo ErrHandle

   Dim i As Long

   cmdDocDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdServiceBossDate.Picture = LoadResPicture("CALENDAR", 0)

   cboMonth.Clear
   For i = 1 To UBound(LongMonthTH)
      cboMonth.AddItem LongMonthTH(i)
   Next i
   If cboMonth.ListCount > 0 Then
      cboMonth.listindex = 0
   End If
   
   fra2.Top = fra1.Top
   fra2.Left = fra1.Left
   fra3.Top = fra1.Top
   fra3.Left = fra1.Left
   fra4.Top = fra1.Top
   fra4.Left = fra1.Left
   
   fra1.BackColor = COLOR_TAB_PANEL
   fra2.BackColor = COLOR_TAB_PANEL
   fra3.BackColor = COLOR_TAB_PANEL
   fra4.BackColor = COLOR_TAB_PANEL
    
   SmartTab1.AddMenu ("สรุปการรับ-จ่ายน้ำมัน")
   SmartTab1.AddMenu ("บันทึกการรับน้ำมัน")
   SmartTab1.AddMenu ("บันทึกการจ่ายน้ำมัน")
   SmartTab1.AddMenu ("รายละเอียดการตัดจ่ายน้ำมัน ")
   SmartTab1.AddMenu ("บันทึกการโอนน้ำมัน/คืนน้ำมัน/ปรับยอดจ่าย")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   optP104.value = True
   
   cboServiceName1.Clone = gCboOfficer
   cboServiceName2.Clone = gCboOfficer
   cboServiceName3.Clone = gCboOfficer
   cboServiceBossName.Clone = gCboOfficer
   
   cboServiceName1.LockLevel = cbsOffice
   cboServiceName2.LockLevel = cbsOffice
   cboServiceName3.LockLevel = cbsOffice
   cboServiceBossName.LockLevel = cbsOffice

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub FillData2()
On Error GoTo ErrHandle

   If grdData2.row <= 0 Then
      cmdShowDetail.Enabled = False
      cmdEdit2.Visible = True
      cmdEdit2.Enabled = False
      cmdDelete2.Visible = True
      cmdDelete2.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   txtReqDocNo.Text = ""
   txtTransferDocNo.Text = ""
      
   txtPetrolGradeCode.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_PETROL_GRADE_CODE)
   txtPetrolGradeDesc.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_PETROL_GRADE_DESC)
   txtUnitPrice.Text = Format_Number(mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_UNIT_PRICE))
   txtRecQuantity.Text = Format_PetrolQuantity(mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REC_QUANTITY))
   txtGroup.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_PETROL_GRADE_GROUP)
   
   If mCArray2(grdData2.row, CONST_2_TRANS_TYPE) = "P" Then
      'ยอดยกมา
      optP104.Enabled = False
      optP104.value = False
      cmdP104.Enabled = False
      optRecNo.Enabled = False
      optRecNo.value = False
      txtRecNo.Enabled = False
      txtRecNo.Text = ""
      txtRecNo.Visible = False
      txtRefDocNo.Text = ""
      txtRefDocNo.Visible = False
      cmdP104.Visible = False

      txtPetrolGradeCode.Enabled = False
      cmdPetrolGrade.Enabled = False
      txtUnitPrice.Enabled = False
      txtRecQuantity.Enabled = False

      cmdEdit2.Enabled = False
      cmdDelete2.Enabled = False
      
      cmdShowDetail.Enabled = False
   Else
      Select Case mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_TYPE)
         Case "P"
            optP104.value = True
            optP104.Enabled = True
            cmdP104.Enabled = True
            optRecNo.Enabled = True
            
            txtPetrolGradeCode.Enabled = True
            cmdPetrolGrade.Enabled = True
            txtUnitPrice.Enabled = True
            txtRecQuantity.Enabled = True
            
            txtRefDocNo.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_DOC)
            txtRecNo.Text = ""
            txtRecNo.Visible = False
            
            txtReqDocNo.Text = ""
            txtTransferDocNo.Text = ""
            
            cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
            cmdDelete2.Enabled = cBoolTag(cmdDelete2.tag)
            
            cmdShowDetail.Enabled = False
            
         Case "S"
            txtReqDocNo.Text = mCArray2(grdData2.row, CONST_2_REQ_DOC_NO)
   
            txtTransferDocNo.Text = ""
            optP104.value = False
            optRecNo.value = False
            txtRefDocNo.Text = ""
            txtRefDocNo.Visible = False
            cmdP104.Visible = False
            txtRecNo.Text = ""
            txtRecNo.Visible = False
            
            optP104.Enabled = False
            cmdP104.Enabled = False
            optRecNo.Enabled = False
            txtRecNo.Enabled = False
            
            txtPetrolGradeCode.Enabled = False
            cmdPetrolGrade.Enabled = False
            txtUnitPrice.Enabled = False
            txtRecQuantity.Enabled = False
            
            cmdEdit2.Enabled = False
            cmdDelete2.Enabled = False
            
            cmdShowDetail.Enabled = cBoolTag(cmdShowDetail.tag)
            
         Case "T"
            txtTransferDocNo.Text = mCArray2(grdData2.row, CONST_2_TRANSFER_DOC_NO)
         
            txtReqDocNo.Text = ""
            optP104.value = False
            optRecNo.value = False
            txtRefDocNo.Text = ""
            txtRefDocNo.Visible = False
            cmdP104.Visible = False
            txtRecNo.Text = ""
            txtRecNo.Visible = False
            
            optP104.Enabled = False
            cmdP104.Enabled = False
            optRecNo.Enabled = False
            txtRecNo.Enabled = False
            
            txtPetrolGradeCode.Enabled = False
            cmdPetrolGrade.Enabled = False
            txtUnitPrice.Enabled = False
            txtRecQuantity.Enabled = False
            
            cmdEdit2.Enabled = False
            cmdDelete2.Enabled = False
            
            cmdShowDetail.Enabled = cBoolTag(cmdShowDetail.tag)
            
         Case Else
            optP104.Enabled = True
            cmdP104.Enabled = True
            optRecNo.Enabled = True
            txtRecNo.Enabled = True
            
            txtPetrolGradeCode.Enabled = True
            cmdPetrolGrade.Enabled = True
            txtUnitPrice.Enabled = True
            txtRecQuantity.Enabled = True
            
            optRecNo.value = True
            txtRecNo.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_DOC)
            txtRefDocNo.Text = ""
            txtRefDocNo.Visible = False
            
            txtReqDocNo.Text = ""
            txtTransferDocNo.Text = ""
            
            cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
            cmdDelete2.Enabled = cBoolTag(cmdDelete2.tag)
            
            cmdShowDetail.Enabled = False
      End Select
   End If
   
   If mStatus = "C" Then
      optP104.Enabled = False
      cmdP104.Enabled = False
      optRecNo.Enabled = False
      txtRecNo.Enabled = False
      
      txtPetrolGradeCode.Enabled = False
      cmdPetrolGrade.Enabled = False
      txtUnitPrice.Enabled = False
      txtRecQuantity.Enabled = False
      
      cmdAdd2.Enabled = False
      cmdEdit2.Enabled = False
      cmdDelete2.Enabled = False
      
      cmdPetrolReq.Enabled = False
      cmdPetrolTransfer.Enabled = False
   End If
   
   mPetrolGradeID = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_PETROL_GRADE_ID)
   mRefPartReqId = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_PART_REQ_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData2")
   err.Raise gErrhandler.LastErrNo, "FillData2", gErrhandler.LastErrMsg
End Sub

Private Sub grdData3_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillData3

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData3_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData3()
On Error GoTo ErrHandle

'   Dim i As Long
'   Dim blnHaveOpen As Boolean
'   Dim strStatus As String
'   Dim lngCount As String

'   lngCount = mCArray3.ItemCount
'
'   If lngCount <= 0 Then
'      GoTo BEFORE_EXIT
'   End If
'
'   For i = 1 To lngCount
'      strStatus = mCArray3.data(grdData3.RowIndex(i), CONST_3_DOC_STATUS)
'      If strStatus = gReqStatus.Open Then
'         blnHaveOpen = True
'         Exit For
'      End If
'   Next i
'   cmdAddP103.Enabled = (Not blnHaveOpen) And cBoolTag(cmdAddP103.Tag)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData3")
   err.Raise gErrhandler.LastErrNo, "FillData3", gErrhandler.LastErrMsg
End Sub

Private Sub mskDocDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskServiceBossDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskServiceBossDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskServiceBossDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optP104_Click()
On Error GoTo ErrHandle

   txtRefDocNo.Visible = True
   cmdP104.Visible = True
   txtRecNo.Visible = False
   If mMode2 = Ready Then
      txtRecNo.Text = ""
      If mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_TYPE) = "P" Then
         txtRefDocNo.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_DOC)
      Else
         txtRecNo.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_DOC)
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optP104_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRecNo_Click()
On Error GoTo ErrHandle
   
   txtRefDocNo.Visible = False
   cmdP104.Visible = False
   txtRecNo.Visible = True
   If mMode2 = Ready Then
      txtRefDocNo.Text = ""
      mRefPartReqId = ""
      If mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_TYPE) = "P" Then
         txtRefDocNo.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_DOC)
      Else
         txtRecNo.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_2_REF_DOC)
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRecNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle

   If index = 0 Then
      fra1.Visible = True
      fra2.Visible = False
      fra3.Visible = False
      fra4.Visible = False
      fra5.Visible = False
   ElseIf index = 1 Then
      fra1.Visible = False
      fra2.Visible = True
      fra3.Visible = False
      fra4.Visible = False
      fra5.Visible = False
   ElseIf index = 2 Then
      fra1.Visible = False
      fra2.Visible = False
      fra3.Visible = True
      fra4.Visible = False
      fra5.Visible = False
   ElseIf index = 3 Then
      fra1.Visible = False
      fra2.Visible = False
      fra3.Visible = False
      fra4.Visible = True
      fra5.Visible = False
   ElseIf index = 4 Then
      fra1.Visible = False
      fra2.Visible = False
      fra3.Visible = False
      fra4.Visible = False
      fra5.Visible = True
   End If
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
      
   If mRefresh Then
   
      If Not GetPetrol("1") Then
         mMode = Initial
         Call SetLocalMode
         Call SetMode(Me, mMode)
         mMode2 = Initial
         Call SetLocalMode2
         cmdP103.Enabled = False
         GoTo BEFORE_EXIT
      End If
            
      If mCArray2.ItemCount > 0 Then
         mMode2 = Ready
      Else
         mMode2 = Initial
      End If
      Call SetLocalMode2
      
      If mCArray3.ItemCount > 0 Then
         cmdP103.Enabled = cBoolTag(cmdP103.tag)
      Else
         cmdP103.Enabled = False
      End If
      
      '------------------------------------------
      
      If Len(Trim$(txtPetrolGradeCode2.Text)) > 0 And Len(mPetrolGradeId2) > 0 Then
         If Not ListPetrolTransPay Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      mRefresh = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   If mMode = Add Then
      
      Call ClearAllGrid
      
      txtDocNo.Locked = False
      cmdDocNo.Enabled = False
      mskDocDate.Enabled = True
      cmdDocDate.Enabled = True
      cmdServiceUnit.Enabled = False
      cmdServiceUnit.Visible = False
      cmdCancelDropUnit.Enabled = False
      cmdCancelDropUnit.Visible = False
      cmdDropUnit.Enabled = False
      cmdDropUnit.Visible = False
                  
      cboMonth.Enabled = True
      txtYear.Locked = False
      cboServiceName1.Locked = False
      cboServiceName2.Locked = False
      cboServiceName3.Locked = False
      cboServiceBossName.Locked = False
      mskServiceBossDate.Enabled = True
      cmdServiceBossDate.Enabled = True
      
      lblYearMonth.Visible = False
      lblMonth.Visible = True
      cboMonth.Visible = True
      lblYear.Visible = True
      txtYear.Visible = True
      
      txtDocNo.Text = ""
      mskDocDate.Text = gConstMskDate
      
      'cboMonth.ListIndex = -1
      'txtYear.Text = ""
      mskServiceBossDate.Text = gConstMskDate
      
      txtDocNo_B.Text = ""
      txtYearMonth_B.Text = ""
      txtServiceCenter_B.Text = ""
      txtDohNo_B.Text = ""
      
      txtDocNo_A.Text = ""
      txtYearMonth_A.Text = ""
      txtServiceCenter_A.Text = ""
      txtDohNo_A.Text = ""
      
      txtPetrolGradeCode2.Text = ""
      
      txtGroup.Text = ""
      
      If mAlreadyLoad Then 'แก้ Form_Load ที่ mMode = Add จะ err
         Me.Enabled = True
         txtDocNo.SetFocus
      End If
      
   ElseIf mMode = Edit Then
   
      txtDocNo.Locked = False
      cmdDocNo.Enabled = False
      mskDocDate.Enabled = True
      cmdDocDate.Enabled = True
      cmdServiceUnit.Enabled = False
      cmdServiceUnit.Visible = False
      cmdCancelDropUnit.Enabled = False
      cmdCancelDropUnit.Visible = False
      cmdDropUnit.Enabled = False
      cmdDropUnit.Visible = False
                        
      cboMonth.Enabled = True
      txtYear.Locked = False
      cboServiceName1.Locked = False
      cboServiceName2.Locked = False
      cboServiceName3.Locked = False
      cboServiceBossName.Locked = False
      mskServiceBossDate.Enabled = True
      cmdServiceBossDate.Enabled = True
   
      lblYearMonth.Visible = True
      lblMonth.Visible = False
      cboMonth.Visible = False
      lblYear.Visible = False
      txtYear.Visible = False
      
      Me.Enabled = True
      txtDocNo.SetFocus
   
   ElseIf mMode = Initial Then
   
      Call ClearAllGrid
   
      txtDocNo.Locked = False
      cmdDocNo.Enabled = True
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
      cmdServiceUnit.Enabled = False
      cmdServiceUnit.Visible = False
      cmdCancelDropUnit.Enabled = False
      cmdCancelDropUnit.Visible = False
      cmdDropUnit.Enabled = False
      cmdDropUnit.Visible = False
               
      cboMonth.Enabled = False
      txtYear.Locked = True
      cboServiceName1.Locked = True
      cboServiceName2.Locked = True
      cboServiceName3.Locked = True
      cboServiceBossName.Locked = True
      mskServiceBossDate.Enabled = False
      cmdServiceBossDate.Enabled = False
      
      lblYearMonth.Visible = True
      lblMonth.Visible = False
      cboMonth.Visible = False
      lblYear.Visible = False
      txtYear.Visible = False
      
      mskDocDate.Text = gConstMskDate
      
      cboMonth.listindex = -1
      txtYear.Text = ""
      cboServiceName1.TextStamp ""
      cboServiceName2.TextStamp ""
      cboServiceName3.TextStamp ""
      cboServiceBossName.TextStamp ""
      mskServiceBossDate.Text = gConstMskDate
      
      'mHeaderCaption = ""
      fraHeader.Caption = mHeaderCaption
      lblYearMonth.Caption = "ประจำเดือน" & space(9) & "พ.ศ." & space(4)
      
      txtDocNo_B.Text = ""
      txtYearMonth_B.Text = ""
      txtServiceCenter_B.Text = ""
      txtDohNo_B.Text = ""
      
      txtDocNo_A.Text = ""
      txtYearMonth_A.Text = ""
      txtServiceCenter_A.Text = ""
      txtDohNo_A.Text = ""
      
      txtPetrolGradeCode2.Text = ""
      txtGroup.Text = ""
   
   ElseIf mMode = Ready Then
   
      cboMonth.Enabled = False
      txtYear.Locked = True
      txtDocNo.Locked = False
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False

'****************************************************************
'****************************************************************
'****************************************************************
'****************************************************************
'****************************************************************
'****************************************************************
      If mDropStatus Then
         cmdDropUnit.Enabled = False
         cmdDropUnit.Visible = False
         cmdServiceUnit.Enabled = cBoolTag(cmdServiceUnit.tag)
         cmdServiceUnit.Visible = Not mNotCar
         cmdCancelDropUnit.Enabled = cBoolTag(cmdCancelDropUnit.tag)
         cmdCancelDropUnit.Visible = Not mNotCar
      Else
         cmdDropUnit.Enabled = cBoolTag(cmdDropUnit.tag) And mDropEnabled
         cmdDropUnit.Visible = Not mNotCar
         cmdServiceUnit.Enabled = False
         cmdServiceUnit.Visible = False
         cmdCancelDropUnit.Enabled = False
         cmdCancelDropUnit.Visible = False
      End If
   
      cboServiceName1.Locked = True
      cboServiceName2.Locked = True
      cboServiceName3.Locked = True
      cboServiceBossName.Locked = True
      mskServiceBossDate.Enabled = False
      cmdServiceBossDate.Enabled = False
      
      lblYearMonth.Visible = True
      lblMonth.Visible = False
      cboMonth.Visible = False
      lblYear.Visible = False
      txtYear.Visible = False
   
   ElseIf mMode = -1 Then
   
      cmdAdd.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdServiceUnit.Enabled = False
      cmdSave.Enabled = False
      cmdCancel.Enabled = False
   
      txtDocNo.Locked = True
      cmdDocNo.Enabled = False
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
               
      cboMonth.Enabled = False
      txtYear.Locked = True
      cboServiceName1.Locked = True
      cboServiceName2.Locked = True
      cboServiceName3.Locked = True
      cboServiceBossName.Locked = True
      mskServiceBossDate.Enabled = False
      cmdServiceBossDate.Enabled = False
      
      lblYearMonth.Visible = True
      lblMonth.Visible = False
      cboMonth.Visible = False
      lblYear.Visible = False
      txtYear.Visible = False
   
   End If
   
   txtDocNo.TabStop = Not txtDocNo.Locked
   txtYear.TabStop = Not txtYear.Locked
   cboServiceName1.TabStop = Not cboServiceName1.Locked
   cboServiceName2.TabStop = Not cboServiceName2.Locked
   cboServiceName3.TabStop = Not cboServiceName3.Locked
   cboServiceBossName.TabStop = Not cboServiceBossName.Locked
   
   If mMode = Add Or mMode = Edit Then
      
      cmdAddP103.Enabled = False
      cmdP103.Enabled = False
      cmdPetrolGrade2.Enabled = False
      txtPetrolGradeCode2.Locked = True
      txtPetrolGradeCode2.TabStop = False
      cmdGo_B.Enabled = False
      cmdGo_A.Enabled = False
      
      cmdPetrolReq.Enabled = False
      cmdPetrolTransfer.Enabled = False
      cmdAddPetrolTransfer.Enabled = False
      cmdAddPetrolReturn.Enabled = False
      cmdAdjustPetro.Enabled = False
      cmdPetrolDetail.Enabled = False
      cmdSearchPetrolTransfer.Enabled = False
      
   ElseIf mMode = Initial Or mMode = Ready Then
      
      Call FillData3
      If mMode = Initial Then
         cmdAddP103.Enabled = False
         cmdPetrolGrade2.Enabled = False
         txtPetrolGradeCode2.Locked = True
         txtPetrolGradeCode2.TabStop = False
      Else
         cmdAddP103.Enabled = cBoolTag(cmdAddP103.tag)
         cmdPetrolGrade2.Enabled = True
         txtPetrolGradeCode2.Locked = False
         txtPetrolGradeCode2.TabStop = True
         
         cmdPetrolReq.Enabled = cBoolTag(cmdPetrolReq.tag)
         cmdPetrolTransfer.Enabled = cBoolTag(cmdPetrolTransfer.tag)
         cmdAddPetrolReturn.Enabled = cBoolTag(cmdAddPetrolReturn.tag)
         cmdAddPetrolTransfer.Enabled = cBoolTag(cmdAddPetrolTransfer.tag)
         cmdAdjustPetro.Enabled = cBoolTag(cmdAdjustPetro.tag)
      End If
      
      If Len(Trim$(txtDocNo_B.Text)) = 0 Then
         cmdGo_B.Enabled = False
      Else
         cmdGo_B.Enabled = True
      End If
      If Len(Trim$(txtDocNo_A.Text)) = 0 Then
         cmdGo_A.Enabled = False
      Else
         cmdGo_A.Enabled = True
      End If
   
   End If
   cmdExit.Enabled = True
   cmdExit.Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode2()
On Error GoTo ErrHandle

   Select Case mMode2
      Case Initial
      
         SmartTab1.Enabled = True
         grdData2.Enabled = True
         
         cmdAdd2.Enabled = cBoolTag(cmdAdd2.tag)
         cmdAdd2.Visible = True
         cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
         cmdEdit2.Visible = False
         cmdDelete2.Enabled = cBoolTag(cmdDelete2.tag)
         cmdDelete2.Visible = False
         cmdSave2.Visible = False
         cmdCancel2.Visible = False
         
         txtPetrolGradeCode.Locked = True
         cmdPetrolGrade.Enabled = False
         optP104.Enabled = False
         txtRefDocNo.Locked = True
         cmdP104.Enabled = False
         optRecNo.Enabled = False
         txtRecNo.Locked = True
         txtUnitPrice.Locked = True
         txtRecQuantity.Locked = True
         
         txtReqDocNo.Text = ""
         txtTransferDocNo.Text = ""
         txtPetrolGradeCode.Text = ""
         optP104.value = False
         txtRefDocNo.Text = ""
         optRecNo.value = False
         txtRecNo.Text = ""
         txtUnitPrice.Text = ""
         txtRecQuantity.Text = ""
         
         txtGroup.Text = ""
         txtRefDocNo.Visible = False
         cmdP104.Visible = False
         txtRecNo.Visible = False
         
         cmdExit.Visible = True
         
      Case Add
      
         SmartTab1.Enabled = False
         grdData2.Enabled = False
      
         cmdAdd2.Enabled = False
         cmdAdd2.Visible = True
         cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
         cmdEdit2.Visible = False
         cmdDelete2.Enabled = cBoolTag(cmdDelete2.tag)
         cmdDelete2.Visible = False
         cmdSave2.Visible = True
         cmdCancel2.Visible = True
                  
         txtPetrolGradeCode.Enabled = True
         txtPetrolGradeCode.Locked = False
         cmdPetrolGrade.Enabled = True
         optP104.Enabled = True
         txtRefDocNo.Enabled = True
         txtRefDocNo.Locked = False
         cmdP104.Enabled = True
         optRecNo.Enabled = True
         txtRecNo.Enabled = True
         txtRecNo.Locked = False
         txtUnitPrice.Enabled = True
         txtUnitPrice.Locked = False
         txtRecQuantity.Enabled = True
         txtRecQuantity.Locked = False
         
         txtReqDocNo.Text = ""
         txtTransferDocNo.Text = ""
         txtPetrolGradeCode.Text = ""
         optP104.value = False
         txtRefDocNo.Text = ""
         optRecNo.value = False
         txtRecNo.Text = ""
         txtUnitPrice.Text = ""
         txtRecQuantity.Text = ""
         txtGroup.Text = ""
         
         txtRefDocNo.Visible = False
         cmdP104.Visible = False
         txtRecNo.Visible = False
         
         'cmdExit.Visible = False
         
         Me.Enabled = True
         txtPetrolGradeCode.SetFocus
         
      Case Ready
      
         SmartTab1.Enabled = True
         grdData2.Enabled = True
      
         cmdAdd2.Enabled = cBoolTag(cmdAdd2.tag)
         cmdAdd2.Visible = True
         cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
         cmdEdit2.Visible = True
         cmdDelete2.Enabled = cBoolTag(cmdDelete2.tag)
         cmdDelete2.Visible = True
         cmdSave2.Visible = False
         cmdCancel2.Visible = False
         
         txtPetrolGradeCode.Locked = False
         cmdPetrolGrade.Enabled = True
         optP104.Enabled = True
         txtRefDocNo.Locked = False
         cmdP104.Enabled = True
         optRecNo.Enabled = True
         txtRecNo.Locked = False
         txtUnitPrice.Locked = False
         txtRecQuantity.Locked = False
         
         cmdExit.Visible = True
         
      Case -1
         
         SmartTab1.Enabled = True
         grdData2.Enabled = True
      
         cmdAdd2.Enabled = False
         cmdEdit2.Enabled = False
         cmdDelete2.Enabled = False
         'cmdSave2.Enabled = False
         'cmdCancel2.Enabled = False
         
         txtPetrolGradeCode.Locked = True
         cmdPetrolGrade.Enabled = False
         optP104.Enabled = False
         txtRefDocNo.Locked = True
         cmdP104.Enabled = False
         optRecNo.Enabled = False
         txtRecNo.Locked = True
         txtUnitPrice.Locked = True
         txtRecQuantity.Locked = True
         
         txtPetrolGradeCode.Text = ""
         optP104.value = False
         txtRefDocNo.Text = ""
         optRecNo.value = False
         txtRecNo.Text = ""
         txtUnitPrice.Text = ""
         txtRecQuantity.Text = ""
         
   End Select
   
   txtPetrolGradeCode.TabStop = Not txtPetrolGradeCode.Locked
   txtRefDocNo.TabStop = Not txtRefDocNo.Locked
   txtRecNo.TabStop = Not txtRecNo.Locked
   txtUnitPrice.TabStop = Not txtUnitPrice.Locked
   txtRecQuantity.TabStop = Not txtRecQuantity.Locked
      
   If mMode2 <> Add Then Call FillData2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode2")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode2", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllGrid()
On Error GoTo ErrHandle

   mCArray1.Clear
   mCGridEx1.Rebind
   grdData1.ColumnAutoResize = True
   mCArray2.Clear
   mCGridEx2.Rebind
   mCArray3.Clear
   mCGridEx3.Rebind
   mCArray4.Clear
   mCGridEx4.Rebind
   mCArray5.Clear
   mCGridEx5.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllGrid")
   err.Raise gErrhandler.LastErrNo, "ClearAllGrid", gErrhandler.LastErrMsg
End Sub

Public Function GetPetrol(pServiceOption As String, Optional pDocNo As String) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData1() As String
   Dim pData2() As String
   Dim pData3() As String
   Dim strID As String
   Dim lngMonth As String
   Dim strYearMonth As String
   Dim strDohNoCar As String
   Dim strStatus As String
   Dim strMeterT As String
   Dim strMeterD As String
   Dim strDohTemp As String

   GetPetrol = False
   
   strServiceName = "E3_GetPetrol"
   
   Call ClearAllGrid
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", pServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If pServiceOption = "1" Or pServiceOption = "3" Then
      strID = mPetrolControlID
   Else
      strID = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(pDocNo)) = 0 Then
      pDocNo = Trim$(txtDocNo.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", pDocNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If pServiceOption <> "3" Then
   
      If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "เลขที่ใบรับ-จ่ายน้ำมัน") Then
         GoTo BEFORE_EXIT
      End If
    
      mDocNO = SASDGetValue(gSASc, lngSout, "DOC_NO")
      txtDocNo.Text = mDocNO
      mPetrolControlID = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_ID")
      
      mYearMonth = SASDGetValue(gSASc, lngSout, "YEAR_MONTH")
         'lngMonth = val(Right$(mYearMonth, 2))
         'cboMonth.listindex = lngMonth - 1
         'txtYear.Text = Left$(mYearMonth, 4)
      strYearMonth = YearMonth(mYearMonth, False)
      lblYearMonth.Caption = "ประจำเดือน " & strYearMonth
      
      mskDocDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"), True)
      mServiceType = SASDGetValue(gSASc, lngSout, "SERVICE_TYPE")
      
      mDohIdCar = SASDGetValue(gSASc, lngSout, "DOH_ID_CAR")
      strDohNoCar = SASDGetValue(gSASc, lngSout, "DOH_NO_CAR")
      If Len(strDohNoCar) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask8)
      Else
         strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask9)
      End If
      
      fraHeader.Caption = GetServiceTypeDesc2(mServiceType)
      If mServiceType = SEVICE_TYPE_CAR_FLAG Then
         fraHeader.Caption = fraHeader.Caption & " " & strDohNoCar
         mNotCar = False
      Else
         mNotCar = True
      End If
      strStatus = CStrDocStatus(SASDGetValue(gSASc, lngSout, "DOC_STATUS"))
      fraHeader.Caption = fraHeader.Caption & " (" & strStatus & ")"
      mStatus = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
      
      cboServiceName1.Text = SASDGetValue(gSASc, lngSout, "SERVICE_NAME1")
      cboServiceName2.Text = SASDGetValue(gSASc, lngSout, "SERVICE_NAME2")
      cboServiceName3.Text = SASDGetValue(gSASc, lngSout, "SERVICE_NAME3")
      cboServiceBossName.Text = SASDGetValue(gSASc, lngSout, "SERVICE_BOSS_NAME")
      mskServiceBossDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SERVICE_BOSS_DATE"), True)
      
      'SASDGetValue(gSASc, lngSout, "CREATE_USER")
      'SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
      mUpdateUser = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
      mUpdateDatetime = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
      
      mDocSTATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
      mPetrolControlId_Parent = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_ID_PARENT")
      
      txtDocNo_B.Text = SASDGetValue(gSASc, lngSout, "B_DOC_NO")
      txtYearMonth_B.Text = YearMonth(SASDGetValue(gSASc, lngSout, "B_YEAR_MONTH"))
      
      strDohNoCar = SASDGetValue(gSASc, lngSout, "B_DOH_NO")
      If Len(strDohNoCar) > 0 Then
         'txtDohNo_B.Text = Format_Machine(strDohNoCar, True)
         If Len(strDohNoCar) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
            strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask8)
         Else
            strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask9)
         End If
         txtDohNo_B.Text = strDohNoCar
      Else
         txtDohNo_B.Text = ""
      End If
      
      If Len(Trim$(txtDocNo_B.Text)) > 0 Then
         cmdGo_B.Enabled = True
         If Len(strDohNoCar) = 0 Then
            txtServiceCenter_B.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         Else
            txtServiceCenter_B.Text = ""
         End If
      Else
         txtServiceCenter_B.Text = ""
         cmdGo_B.Enabled = False
      End If
      
      txtDocNo_A.Text = SASDGetValue(gSASc, lngSout, "A_DOC_NO")
      txtYearMonth_A.Text = YearMonth(SASDGetValue(gSASc, lngSout, "A_YEAR_MONTH"))
      
      strDohNoCar = SASDGetValue(gSASc, lngSout, "A_DOH_NO")
      If Len(strDohNoCar) > 0 Then
         'txtDohNo_A.Text = Format_Machine(strDohNoCar, True)
         If Len(strDohNoCar) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
            strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask8)
         Else
            strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask9)
         End If
         txtDohNo_A.Text = strDohNoCar
      Else
         txtDohNo_A.Text = ""
      End If
      
      If Len(txtDocNo_A.Text) > 0 Then
         cmdGo_A.Enabled = True
         If Len(strDohNoCar) = 0 Then
            txtServiceCenter_A.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         Else
            txtServiceCenter_A.Text = ""
         End If
      Else
         txtServiceCenter_A.Text = ""
         cmdGo_A.Enabled = False
      End If
      
      If Len(txtDocNo_A.Text) = 0 Then
         mDropEnabled = True
      Else
         mDropEnabled = False
      End If
      
      If Len(txtDocNo_A.Text) = 0 And mDocSTATUS = gReqStatus.Close Then
         mDropStatus = True
      Else
         mDropStatus = False
      End If
      
   ' สำหรับการยุบหน่วยบริการ
      mP126_Remark = SASDGetValue(gSASc, lngSout, "P126_REMARK")
      mP126_DocNo = SASDGetValue(gSASc, lngSout, "P126_DOC_NO")
      mP126_DocDate = UserDateToThai(SASDGetValue(gSASc, lngSout, "P126_DOC_DATE"), True)
      
      ReDim pData1(CONST_1_COUNT) As String
      ReDim pData2(CONST_2_COUNT) As String
      ReDim pData3(CONST_3_COUNT) As String
   
   '***********************************************************************************
   
      lngRecordCount = Val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT_N"))
      For i = 1 To lngRecordCount
         
         lngRow = i - 1
         
         pData1(CONST_1_PETROL_GRADE_GROUP) = SASDGetValue_Array(gSASc, lngSout, "GROUP_NAME_T1", lngRow)
         pData1(CONST_1_PETROL_GRADE_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_ID_N", lngRow)
         pData1(CONST_1_PETROL_GRADE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE_N", lngRow)
         pData1(CONST_1_PETROL_GRADE_DESC) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_DESC_N", lngRow)
         pData1(CONST_1_UNIT_PRICE) = Format$(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_N", lngRow), "#,##0.00")
         pData1(CONST_1_P_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "P_QUANTITY", lngRow))
         pData1(CONST_1_R_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "R_QUANTITY", lngRow))
         pData1(CONST_1_SUM_PAY_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "SUM_PAY_QUANTITY", lngRow))
         pData1(CONST_1_SUM_BALANCE) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "SUM_BALANCE", lngRow))
         
         If Not mCArray1.Add(pData1) Then
            GoTo BEFORE_EXIT
         End If
         
      Next i
      
      mCGridEx1.Rebind
      grdData1.ColumnAutoResize = True
      
   '***********************************************************************************
   
      lngRecordCount = Val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT_P"))
      For i = 1 To lngRecordCount
         
         lngRow = i - 1
         
         pData2(CONST_2_PETROL_GRADE_GROUP) = SASDGetValue_Array(gSASc, lngSout, "GROUP_NAME_T2", lngRow)
         pData2(CONST_2_PETROL_GRADE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE_P", lngRow)
         pData2(CONST_2_PETROL_GRADE_DESC) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_DESC_P", lngRow)
         pData2(CONST_2_REC_TRANS_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "REC_TRANS_DATE", lngRow), True)
         pData2(CONST_2_REF_TYPE) = SASDGetValue_Array(gSASc, lngSout, "REF_TYPE", lngRow)
         pData2(CONST_2_REF_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "REF_PART_REQ_ID", lngRow)
         pData2(CONST_2_REF_DOC) = SASDGetValue_Array(gSASc, lngSout, "REF_DOC", lngRow)
         pData2(CONST_2_UNIT_PRICE) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow), 2, True)
         pData2(CONST_2_REC_QUANTITY) = Format_Number(Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "REC_QUANTITY", lngRow)), 1, True)
         pData2(CONST_2_BALANCE_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "LEFT_QUANTITY", lngRow), 1, True)
         pData2(CONST_2_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER_P", lngRow)
         'pData2(CONST_2_UPDATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATE", lngRow))
         pData2(CONST_2_UPDATE_DATE) = Right$(SASDGetValue_Array(gSASc, lngSout, "REC_TRANS_DATETIME", lngRow), 8)
         pData2(CONST_2_PETROL_TRANS_REC_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_TRANS_REC_ID", lngRow)
         pData2(CONST_2_PETROL_GRADE_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_ID_P", lngRow)
         pData2(CONST_2_PETROL_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_REQ_ID", lngRow)
         pData2(CONST_2_REQ_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "REQ_DOC_NO", lngRow)
         pData2(CONST_2_PETROL_TRANSFER_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_TRANSFER_ID", lngRow)
         pData2(CONST_2_TRANSFER_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "TRANSFER_DOC_NO", lngRow)
         pData2(CONST_2_TRANS_TYPE) = SASDGetValue_Array(gSASc, lngSout, "TRANS_TYPE", lngRow)
         pData2(CONST_2_TRANSFER_PETROL_CONTROL_ID) = SASDGetValue_Array(gSASc, lngSout, "TRANSFER_PETROL_CONTROL_ID", lngRow)
         
         If Not mCArray2.Add(pData2) Then
            GoTo BEFORE_EXIT
         End If
         
      Next i
      
      mCGridEx2.Rebind
   
   '***********************************************************************************
   
      lngRecordCount = Val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT_M"))
      For i = 1 To lngRecordCount
         
         lngRow = i - 1
         
         pData3(CONST_3_UPDATE_STOCK_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_STOCK_DATETIME", lngRow))
         pData3(CONST_3_RECEIVE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "RECEIVE_DATE", lngRow))
         pData3(CONST_3_DOC_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "DOC_DATE", lngRow), True)
         pData3(CONST_3_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "DOC_NO", lngRow)
         strDohTemp = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
         If Len(strDohTemp) = 0 Then
            pData3(CONST_3_DOH_NO) = strDohTemp
         Else
            pData3(CONST_3_DOH_NO) = Format_Machine(strDohTemp, True)
         End If
           strMeterT = SASDGetValue_Array(gSASc, lngSout, "METER", lngRow)
           strMeterD = SASDGetValue_Array(gSASc, lngSout, "METER_D", lngRow)
         pData3(CONST_3_METER) = FormatMeter(strMeterT, strMeterD)
         pData3(CONST_3_FLAG_FOR_JOB) = SASDGetValue_Array(gSASc, lngSout, "FLAG_FOR_JOB", lngRow)
         If pData3(CONST_3_FLAG_FOR_JOB) = CONST_FLAG_FOR_JOB_LUBRICATE Then
            pData3(CONST_3_FLAG_FOR_JOB_NAME) = CONST_FLAG_FOR_JOB_LUBRICATE_NAME
         ElseIf pData3(CONST_3_FLAG_FOR_JOB) = CONST_FLAG_FOR_JOB_REPAIR Then
            pData3(CONST_3_FLAG_FOR_JOB_NAME) = CONST_FLAG_FOR_JOB_REPAIR_NAME
         Else
            pData3(CONST_3_FLAG_FOR_JOB_NAME) = CONST_FLAG_FOR_JOB_OTHER_NAME
         End If
         pData3(CONST_3_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
         pData3(CONST_3_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "DOC_STATUS", lngRow)
         pData3(CONST_3_DOC_STATUS_NAME) = CStrCutStatus(pData3(CONST_3_DOC_STATUS))
         pData3(CONST_3_RECEIVE_NAME) = SASDGetValue_Array(gSASc, lngSout, "RECEIVE_NAME", lngRow)
         pData3(CONST_3_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
         pData3(CONST_3_CREATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
         pData3(CONST_3_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
         pData3(CONST_3_UPDATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATETIME", lngRow))
         pData3(CONST_3_PETROL_REQUEST_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_REQUEST_ID", lngRow)
         
         If Not mCArray3.Add(pData3) Then
            GoTo BEFORE_EXIT
         End If
         
      Next i
      
      mCGridEx3.Rebind
      
      If mCArray3.ItemCount > 0 Then
         cmdP103.Enabled = cBoolTag(cmdP103.tag)
      Else
         cmdP103.Enabled = False
      End If
'***********************************************************************************

   Else
      If Not SASDShow_Return_Get(gSASc, lngSout, , , False) Then
         GoTo BEFORE_EXIT
      End If
      
      cboServiceName1.Text = SASDGetValue(gSASc, lngSout, "SERVICE_NAME1")
      cboServiceName2.Text = SASDGetValue(gSASc, lngSout, "SERVICE_NAME2")
      cboServiceName3.Text = SASDGetValue(gSASc, lngSout, "SERVICE_NAME3")
      cboServiceBossName.Text = SASDGetValue(gSASc, lngSout, "SERVICE_BOSS_NAME")
   End If
   
   
   GetPetrol = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrol")
   err.Raise gErrhandler.LastErrNo, "GetPetrol", gErrhandler.LastErrMsg
End Function

Private Function CStrDocStatus(pStatus As String) As String
On Error GoTo ErrHandle
   
   Dim strResult As String
   
   CStrDocStatus = ""
   
   If pStatus = gReqStatus.Close Then
         strResult = CONST_DOC_STATUS_CLOSE
   ElseIf pStatus = gReqStatus.Open Then
      strResult = CONST_DOC_STATUS_OPEN
   Else
      strResult = CONST_DOC_STATUS_NULL
   End If
   
   CStrDocStatus = strResult
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CStrDocStatus")
   err.Raise gErrhandler.LastErrNo, "CStrDocStatus", gErrhandler.LastErrMsg
End Function

Private Function CStrCutStatus(pStatus As String) As String
On Error GoTo ErrHandle

   Dim strResult As String
   
   CStrCutStatus = ""
   
   If pStatus = gReqStatus.Close Then
      strResult = CONST_DOC_STATUS_CUT
   Else
      strResult = CONST_DOC_STATUS_UNCUT
   End If
   
   CStrCutStatus = strResult

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CStrCutStatus")
   err.Raise gErrhandler.LastErrNo, "CStrCutStatus", gErrhandler.LastErrMsg
End Function



Private Sub InitGrid1()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CGrdArray

   Call Grid_Init_Default(grdData1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มน้ำมัน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดยกมา", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เบิกใหม่", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมน้ำมันที่ใช้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดเหลือยกไป", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 11

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_1_COUNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)
   
   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   grdData1.AllowEdit = False
   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CGrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มน้ำมัน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่รับ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลาบันทึก", 4, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANS_REC_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REF_TYPE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REF_PART_REQ_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_DOC_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANSFER_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANSFER_DOC_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANSFER_PETROL_CONTROL_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 24

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_2_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)
   
   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = True
   grdData2.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid3()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx3 = New CGridEX
   Set mCArray3 = New CGrdArray

   Call Grid_Init_Default(grdData3, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกจ่ายน้ำมัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับน้ำมัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบสั่งจ่ายน้ำมัน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งจ่ายน้ำมัน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการซ่อม", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้รับของ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth)
   Call mCArray3.init(CONST_3_COUNT)
   Call mCGridEx3.InitObject(grdData3, mCArray3, , False)
   
   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = True
   grdData3.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid3")
   err.Raise gErrhandler.LastErrNo, "InitGrid3", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid4()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx4 = New CGridEX
   Set mCArray4 = New CGrdArray

   Call Grid_Init_Default(grdData4, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่รับ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่จ่าย", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่ายน้ำมัน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งจ่ายน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANS_REC_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_TYPE", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 17

   Call CrateGrid(grdData4, m_GXColumns, m_TotalWidth)
   Call mCArray4.init(CONST_4_COUNT)
   Call mCGridEx4.InitObject(grdData4, mCArray4, , False)

   mCGridEx4.AutoSortColumn = False
   mCGridEx4.NotColumnResize = True
   grdData4.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid4")
   err.Raise gErrhandler.LastErrNo, "InitGrid4", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid5()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx5 = New CGridEX
   Set mCArray5 = New CGrdArray

   Call Grid_Init_Default(grdData5, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)

   m_TotalWidth = 17

   Call CrateGrid(grdData5, m_GXColumns, m_TotalWidth)
   Call mCArray5.init(CONST_5_COUNT)
   Call mCGridEx5.InitObject(grdData5, mCArray5, , False)

   mCGridEx5.AutoSortColumn = False
   mCGridEx5.NotColumnResize = True
   grdData5.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid5")
   err.Raise gErrhandler.LastErrNo, "InitGrid5", gErrhandler.LastErrMsg
End Sub

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle

   VAlidateData = False

   If mMode = Add Then
      If cboMonth.listindex < 0 Then
         MsgBox GetMsg(Missing_Data, "ประจำเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboMonth.Enabled Then
            cboMonth.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Year(txtYear, True, " พ.ศ. ") Then
         Me.Enabled = True
         If txtYear.Enabled Then
            txtYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(cboServiceBossName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หัวหน้าหน่วยบริการหล่อลื่น"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboServiceBossName.Enabled Then
         cboServiceBossName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_MaskEd(mskServiceBossDate, "วันที่ หัวหน้าหน่วยบริการหล่อลื่น", True) Then
      Me.Enabled = True
      If mskServiceBossDate.Enabled Then
         mskServiceBossDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_MaskEd(mskDocDate, "วันที่", True) Then
      Me.Enabled = True = True
      If mskDocDate.Enabled Then
         mskDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   VAlidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData2() As Boolean
On Error GoTo ErrHandle

   ValidateData2 = False

   If Len(Trim$(txtPetrolGradeCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolGradeCode.Enabled Then
         txtPetrolGradeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Len(txtPetrolGradeDesc.Text) = 0 Then
         If Not GetPetrolGrade Then
            Me.Enabled = True
            If txtPetrolGradeCode.Enabled Then
               txtPetrolGradeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
   End If
   
   If optP104.value Then
      If Len(Trim$(txtRefDocNo.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "เลขที่ใบเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cmdP104.Enabled Then
            cmdP104.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf optRecNo.value Then
      If Len(Trim$(txtRecNo.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "เลขที่ใบบันทึก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtRecNo.Enabled Then
            txtRecNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      MsgBox GetMsg(Reguire_OptionButton, "เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If optP104.Enabled Then
         optP104.SetFocus
         optP104.value = False
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtUnitPrice.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ราคาต่อหน่วย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtUnitPrice.Enabled Then
         txtUnitPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Val(txtUnitPrice.Text) <= 0 Or Not IsNumeric(txtUnitPrice.Text) Then
      MsgBox GetMsg(Invalid_Data, "ราคาต่อหน่วย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtUnitPrice.Enabled Then
         txtUnitPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(Format$(txtUnitPrice.Text, "0.00")) > 17 Then
      MsgBox GetMsg(Invalid_Data, "ราคาต่อหน่วย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtUnitPrice.Enabled Then
         txtUnitPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRecQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtRecQuantity.Enabled Then
         txtRecQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Val(Format_Number(txtRecQuantity.Text, 0, False)) <= 0 Or Not IsNumeric(Format_Number(txtRecQuantity.Text, 0, False)) Then
      MsgBox GetMsg(Invalid_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtRecQuantity.Enabled Then
         txtRecQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData2")
   err.Raise gErrhandler.LastErrNo, "ValidateData2", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolGrade(Optional pOption As Long = 1) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strID As String
   Dim strDesc As String
   Dim strCode As String
   Dim strUnit As String
   Dim strGroup As String

   GetPetrolGrade = False
   
   strServiceName = "E3_GetPetrolGrade"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If pOption = 1 Then
      strCode = Trim$(txtPetrolGradeCode.Text)
   Else
      strCode = Trim$(txtPetrolGradeCode2.Text)
   End If

   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", strCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "รหัสชนิดน้ำมัน") Then
      GoTo BEFORE_EXIT
   End If

   strID = gSASc.SASDGetValue(lngSout, "PETROL_GRADE_ID")
   strDesc = gSASc.SASDGetValue(lngSout, "PETROL_GRADE_DESC")
   strUnit = gSASc.SASDGetValue(lngSout, "UNIT_SHORT_NAME")
   strGroup = gSASc.SASDGetValue(lngSout, "GROUP_SHORT_NAME")
   
   If pOption = 1 Then
      txtPetrolGradeDesc.Text = strDesc
      mPetrolGradeID = strID
      txtGroup.Text = strGroup
   Else
      txtPetrolGradeDesc2.Text = strDesc
      mPetrolGradeId2 = strID
      txtUnitShortName2.Text = strUnit
      txtGroup2.Text = strGroup
   End If

   GetPetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "GetPetrolGrade", gErrhandler.LastErrMsg
End Function

Public Sub RefreshGrid()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
   Call ClearAllGrid
   If Not GetPetrol("1") Then
      GoTo BEFORE_EXIT
   End If
   If Not ListReturnTransfer Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "RefreshGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdShowDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim ref_type As String
   
   ref_type = mCArray2.data(grdData2.row, CONST_2_REF_TYPE)
   
   Select Case ref_type
      Case "T"   'การโอน
         Dim frmS As frmEMSS369
         Set frmS = New frmEMSS369
         
         frmS.ServiceOptionEx = True
         frmS.PetrolControlID = mPetrolControlID
         frmS.TransferPetrolControlID = mCArray2(grdData2.row, CONST_2_TRANSFER_PETROL_CONTROL_ID)
         frmS.DocNo = mCArray2(grdData2.row, CONST_2_REF_DOC)
         frmS.ServiceType = mServiceType
         frmS.DohID = mDohIdCar
         frmS.DohNo = mDohNo
         frmS.YearMonth = mYearMonth
         Call Openform_Child(frmS, , True)
         
      Case "S"  'ใบสั่งจ่าย
         Dim frmT As frmEMSS365
         Set frmT = New frmEMSS365
         
         frmT.ServiceType = mServiceType
         frmT.PetrolControlID = mPetrolControlID
         frmT.Status = "R"
         frmT.CarID = mDohIdCar
         frmT.DocNo = mCArray2.data(grdData2.row, CONST_2_REF_DOC)
         frmT.FromShowDetail = True
         
         Call Openform_Child(frmT, , True)
      
'      Case "S"  'ใบสั่งจ่าย
'         Dim frmT As frmEMSS398
'         Set frmT = New frmEMSS398
'
'         frmT.servicetype = mServiceType
'         frmT.PetrolControlID = mPetrolControlID
'         frmT.Status = "R"
'         frmT.CarID = mDohIdCar
'         frmT.DocNo = mCArray2.data(grdData2.row, CONST_2_REF_DOC)
'         frmT.FromShowDetail = True
'
'         Call Openform_Child(frmT, , True)
   End Select
   
   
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
