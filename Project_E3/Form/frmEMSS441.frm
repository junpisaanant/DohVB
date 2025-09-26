VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS441 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS441.frx":0000
   ClientHeight    =   7035
   ClientLeft      =   1050
   ClientTop       =   2595
   ClientWidth     =   11715
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   11715
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame8 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   60
      TabIndex        =   39
      Top             =   0
      Width           =   11535
      Begin EMS.SmartTextBox txtFromDesc 
         Height          =   315
         Left            =   2280
         TabIndex        =   1
         Top             =   180
         Width           =   2775
         _ExtentX        =   4895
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
         Left            =   10140
         TabIndex        =   3
         Top             =   180
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14936298
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPeriod 
         Height          =   315
         Left            =   9240
         TabIndex        =   2
         Top             =   180
         Width           =   375
         _ExtentX        =   661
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
         Left            =   1440
         TabIndex        =   0
         Top             =   180
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14936298
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "งวด"
         Height          =   255
         Left            =   8520
         TabIndex        =   49
         Top             =   180
         Width           =   675
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   9480
         TabIndex        =   41
         Top             =   180
         Width           =   615
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   135
         TabIndex        =   40
         Top             =   180
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   5940
      TabIndex        =   28
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   4800
      TabIndex        =   27
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   30
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   29
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   3660
      TabIndex        =   26
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   2520
      TabIndex        =   25
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำรายงานความก้าวหน้าฯ"
      Height          =   300
      Left            =   120
      TabIndex        =   24
      Top             =   6600
      Width           =   2355
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   32
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5115
      Left            =   60
      TabIndex        =   31
      Top             =   570
      Width           =   11535
      Begin GridEX20.GridEX grdData2 
         Height          =   2355
         Left            =   8520
         TabIndex        =   15
         Top             =   120
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   4154
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS441.frx":0005
         Column(2)       =   "frmEMSS441.frx":00FD
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS441.frx":0205
         FormatStyle(2)  =   "frmEMSS441.frx":02E5
         FormatStyle(3)  =   "frmEMSS441.frx":0441
         FormatStyle(4)  =   "frmEMSS441.frx":04F1
         FormatStyle(5)  =   "frmEMSS441.frx":05A5
         FormatStyle(6)  =   "frmEMSS441.frx":067D
         ImageCount      =   0
         PrinterProperties=   "frmEMSS441.frx":0735
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00FFFFFF&
         Height          =   1785
         Left            =   120
         TabIndex        =   37
         Top             =   3240
         Width           =   8325
         Begin VB.CommandButton cmdOil 
            Caption         =   "..."
            Height          =   300
            Left            =   2880
            TabIndex        =   10
            Top             =   900
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   3840
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   1290
            Width           =   300
         End
         Begin VB.CommandButton cmdAddRec 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   6930
            TabIndex        =   14
            Top             =   1260
            Width           =   1275
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   2520
            TabIndex        =   12
            Top             =   1290
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOilID 
            Height          =   315
            Left            =   2520
            TabIndex        =   9
            Top             =   900
            Width           =   315
            _ExtentX        =   556
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtOil_name 
            Height          =   315
            Left            =   3240
            TabIndex        =   11
            Top             =   900
            Width           =   2775
            _ExtentX        =   4895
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
         Begin MSMask.MaskEdBox mskMachineID 
            Height          =   300
            Left            =   2520
            TabIndex        =   5
            Top             =   180
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14936298
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRepair_type_name 
            Height          =   315
            Left            =   2520
            TabIndex        =   8
            Top             =   540
            Width           =   3495
            _ExtentX        =   6165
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
         Begin EMS.SmartTextBox txtMake_Name 
            Height          =   315
            Left            =   4860
            TabIndex        =   6
            Top             =   180
            Width           =   1155
            _ExtentX        =   2037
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
         Begin EMS.SmartTextBox txtModel_Name 
            Height          =   315
            Left            =   6600
            TabIndex        =   7
            Top             =   180
            Width           =   1575
            _ExtentX        =   2778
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รุ่น"
            Height          =   195
            Left            =   6300
            TabIndex        =   52
            Top             =   180
            Width           =   210
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            Height          =   195
            Left            =   4485
            TabIndex        =   51
            Top             =   180
            Width           =   300
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการซ่อม"
            Height          =   195
            Left            =   1320
            TabIndex        =   48
            Top             =   540
            Width           =   1125
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความก้าวหน้าการซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   960
            TabIndex        =   43
            Top             =   900
            Width           =   1515
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่คาดว่าจะซ่อมแล้วเสร็จ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   600
            TabIndex        =   42
            Top             =   1290
            Width           =   1875
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            Height          =   195
            Left            =   1110
            TabIndex        =   38
            Top             =   180
            Width           =   1365
         End
      End
      Begin GridEX20.GridEX grdData3 
         Height          =   2205
         Left            =   8520
         TabIndex        =   16
         Top             =   2820
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   3889
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS441.frx":090D
         Column(2)       =   "frmEMSS441.frx":0A39
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS441.frx":0B41
         FormatStyle(2)  =   "frmEMSS441.frx":0C9D
         FormatStyle(3)  =   "frmEMSS441.frx":0D4D
         FormatStyle(4)  =   "frmEMSS441.frx":0E01
         FormatStyle(5)  =   "frmEMSS441.frx":0ED9
         FormatStyle(6)  =   "frmEMSS441.frx":0F91
         ImageCount      =   0
         PrinterProperties=   "frmEMSS441.frx":1071
      End
      Begin GridEX20.GridEX grdData1 
         Height          =   3135
         Left            =   120
         TabIndex        =   4
         Top             =   90
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   5530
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS441.frx":1249
         FormatStyle(2)  =   "frmEMSS441.frx":1329
         FormatStyle(3)  =   "frmEMSS441.frx":1485
         FormatStyle(4)  =   "frmEMSS441.frx":1535
         FormatStyle(5)  =   "frmEMSS441.frx":15E9
         FormatStyle(6)  =   "frmEMSS441.frx":16C1
         ImageCount      =   0
         PrinterProperties=   "frmEMSS441.frx":1779
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบเบิกที่ยังไม่ได้รับ"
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
         Left            =   9240
         TabIndex        =   50
         Top             =   2640
         Width           =   1455
      End
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9480
      TabIndex        =   23
      Top             =   6180
      Width           =   1605
      _ExtentX        =   2831
      _ExtentY        =   556
      BorderWidth     =   0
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
   Begin EMS.SmartTextBox txtUpdater 
      Height          =   315
      Left            =   6600
      TabIndex        =   22
      Top             =   6180
      Width           =   1620
      _ExtentX        =   2858
      _ExtentY        =   556
      BorderWidth     =   0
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
   Begin EMS.SmartTextBox txtCreateDate 
      Height          =   315
      Left            =   3480
      TabIndex        =   21
      Top             =   6180
      Width           =   1605
      _ExtentX        =   2831
      _ExtentY        =   556
      BorderWidth     =   0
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
   Begin EMS.SmartTextBox txtCreater 
      Height          =   315
      Left            =   840
      TabIndex        =   20
      Top             =   6180
      Width           =   1620
      _ExtentX        =   2858
      _ExtentY        =   556
      BorderWidth     =   0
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
   Begin EMS.SmartTextBox txtRemark 
      Height          =   360
      Left            =   840
      TabIndex        =   17
      Top             =   5730
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   250
      MultiLine       =   -1  'True
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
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
   Begin VB.Frame Frame11 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ลงชื่อ หน.ซ่อม"
      Height          =   435
      Left            =   6960
      TabIndex        =   45
      Top             =   5700
      Width           =   4635
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   4290
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   30
         Width           =   300
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   3090
         TabIndex        =   18
         Top             =   30
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboReportName 
         Height          =   315
         Left            =   420
         TabIndex        =   53
         Top             =   30
         Width           =   2280
         _ExtentX        =   4022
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ลงชื่อ"
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   -60
         TabIndex        =   47
         Top             =   60
         Width           =   435
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   2550
         TabIndex        =   46
         Top             =   60
         Width           =   495
      End
   End
   Begin VB.Label Label10 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "หมายเหตุ"
      Height          =   195
      Left            =   120
      TabIndex        =   44
      Top             =   5730
      Width           =   675
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   255
      Left            =   240
      TabIndex        =   36
      Top             =   6180
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   375
      Left            =   2640
      TabIndex        =   35
      Top             =   6180
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   375
      Left            =   8400
      TabIndex        =   34
      Top             =   6180
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   375
      Left            =   5760
      TabIndex        =   33
      Top             =   6180
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS441"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS441"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "รายงานความก้าวหน้าของการซ่อมฯ"

Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"

Private MainMode As Enum_ScrMode

Private Const CONST_N_COL_COUNT = 18
Private Const CONST_N_NUMBER = 0
Private Const CONST_N_DOH_NO = 1
Private Const CONST_N_IN_REPAIR_DATE = 2
Private Const CONST_N_SUM_FAIL_DAY = 3
Private Const CONST_N_PROG_REPAIR_NAME = 4
Private Const CONST_N_EST_FINISH_DATE = 5
Private Const CONST_N_REPAIR_REQ_DOC_NO = 6
Private Const CONST_N_REPAIR_REQ_ID = 7
Private Const CONST_N_DOH_ID = 8
Private Const CONST_N_EQ_MAKE_CODE = 9
Private Const CONST_N_EQ_MAKE_NAME = 10
Private Const CONST_N_EQ_MODEL_CODE = 11
Private Const CONST_N_EQ_MODEL_NAME = 12
Private Const CONST_N_PROG_REPAIR_CODE = 13
Private Const CONST_N_REPAIR_TYPE_ID = 14
Private Const CONST_N_REPAIR_TYPE_CODE = 15
Private Const CONST_N_REPAIR_TYPE_NAME = 16
Private Const CONST_N_OUT_REPAIR_DATE = 17

Private Const CONST_Q_COL_COUNT = 4
Private Const CONST_Q_EQ_SYSTEM_CODE = 0
Private Const CONST_Q_EQ_SYSTEM_NAME = 1
Private Const CONST_Q_REPAIR_REQ_ID = 2
Private Const CONST_Q_EQ_SYSTEM_ID = 3

Private Const CONST_R_COL_COUNT = 4
Private Const CONST_R_PART_REQ_DOC_NO = 0
Private Const CONST_R_PART_REQ_DOC_DATE = 1
Private Const CONST_R_REPAIR_REQ_ID = 2
Private Const CONST_R_PART_REQ_ID = 3

'*********** ARRAY ************
Private mCArray1 As CgrdArray
Private mCArray2 As CgrdArray
Private mCArray3 As CgrdArray

Private mCGridEx1 As CGridEX
Private mCGridEx2 As CGridEX
Private mCGridEx3 As CGridEX

Private mCArray2_1 As CgrdArray
Private mCArray3_1 As CgrdArray

Private mOrg_ID As String
Private mPROG_REPORT_ID As String
Private mREPAIR_REQ_ID As String

Private mGetProgReportOption As String

Private Sub cmdAddRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Detail Then GoTo BEFORE_EXIT
   Call Add_Data_To_Grid

BEFORE_EXIT:
   grdData1.enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Detail() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim intLenght As Integer

   Validate_Detail = False
   
   If Len(txtOilID.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtOilID.enabled Then
         txtOilID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtOil_name.Text) = 0 Then
      If Not GetProgRepair Then
         MsgBox GetMsg(Invalid_Data, "ความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtOilID.enabled Then
            txtOilID.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(mskDate(1).Text) = gConstMskDate Then    '***** วันที่คาดว่าจะซ่อมแล้วเสร็จ
      MsgBox GetMsg(Missing_Data, "วันที่คาดว่าจะซ่อมแล้วเสร็จ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskDate(1).enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDate(1).Text, True, , "วันที่คาดว่าจะซ่อมแล้วเสร็จ", , False) Then
         Me.enabled = True
         If mskDate(1).enabled And mskDate(1).Visible Then
            mskDate(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Function Validate_HeadData() As Boolean
On Error GoTo ErrHandle
Dim i As Long

   Validate_HeadData = False
   
   If Trim$(mskDate(0).Text) = gConstMskDate Then    '***** วันที่ พ.6-03
      MsgBox GetMsg(Missing_Data, "วันที่ พ.6-03"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDate(0).Text, True, , "วันที่ พ.6-03") Then
         Me.enabled = True
         If mskDate(0).enabled And mskDate(0).Visible Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(cboReportName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หัวหน้าหน่วยปรับซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If cboReportName.enabled Then
         cboReportName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDate(2).Text) = gConstMskDate Then    '***** วันที่ลงนาม
      MsgBox GetMsg(Missing_Data, "วันที่ลงนาม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskDate(2).enabled Then
         mskDate(2).SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDate(2).Text, True, , "วันที่ลงนาม") Then
         Me.enabled = True
         If mskDate(2).enabled And mskDate(2).Visible Then
            mskDate(2).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If DateCompare(mskDate(0).Text, mskDate(2).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ลงนาม", " วันที่ลงนามต้องไม่น้อยกว่าวันที่ พ.6-03"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If mskDate(2).enabled Then
            mskDate(2).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
'   If Len(txtOilID.Text) = 0 Then
'      MsgBox GetMsg(Missing_Data, "ความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.enabled = True
'      If txtOilID.enabled Then
'         txtOilID.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Len(txtOil_name.Text) = 0 Then
'      MsgBox GetMsg(Invalid_Data, "ความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.enabled = True
'      If txtOilID.enabled Then
'         txtOilID.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If

'   If Trim$(mskDate(1).Text) = gConstMskDate Then    '***** วันที่คาดว่าจะซ่อมแล้วเสร็จ
'      MsgBox GetMsg(Missing_Data, "วันที่คาดว่าจะซ่อมแล้วเสร็จ"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.enabled = True
'      If mskDate(1).enabled Then
'         mskDate(1).SetFocus
'      End If
'      GoTo BEFORE_EXIT:
'   Else
'      If Not Validate_Date(mskDate(1).Text, True, , "วันที่คาดว่าจะซ่อมแล้วเสร็จ") Then
'         Me.enabled = True
'         If mskDate(1).enabled And mskDate(1).Visible Then
'            mskDate(1).SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   For i = 1 To mCArray1.ItemCount
      If Len(Trim$(mCArray1.Data(i, CONST_N_PROG_REPAIR_CODE))) = 0 Then
         MsgBox GetMsg(Missing_Data, "รหัสความก้าวหน้าการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         grdData1.row = i
         If txtOilID.enabled And txtOilID.Visible Then
            txtOilID.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(mCArray1.Data(i, CONST_N_EST_FINISH_DATE))) = 0 Then
         MsgBox GetMsg(Missing_Data, "วันที่คาดว่าจะซ่อมแล้วเสร็จ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         grdData1.row = i
         If mskDate(0).enabled And mskDate(0).Visible Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i

   Validate_HeadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_HeadData")
   err.Raise gErrhandler.LastErrNo, "Validate_HeadData", gErrhandler.LastErrMsg
End Function

Private Sub Add_Data_To_Grid()
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_N_COL_COUNT) As String

   pData(CONST_N_PROG_REPAIR_CODE) = Trim$(txtOilID.Text)
   pData(CONST_N_PROG_REPAIR_NAME) = Trim$(txtOil_name.Text)
   If mskDate(1).Text <> gConstMskDate Then
      pData(CONST_N_EST_FINISH_DATE) = mskDate(1).Text
   Else
      pData(CONST_N_EST_FINISH_DATE) = ""
   End If

   mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_PROG_REPAIR_CODE) = pData(CONST_N_PROG_REPAIR_CODE)
   mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_PROG_REPAIR_NAME) = pData(CONST_N_PROG_REPAIR_NAME)
   mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_EST_FINISH_DATE) = pData(CONST_N_EST_FINISH_DATE)
   mCGridEx1.RefreshRowIndex (grdData1.row)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
End Sub


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MainMode = edit Then
      If GetMainData(CONST_SERVICE_OPTION_SEARCH) Then
         MainMode = Ready
         Call FillDataGrdData1
         Call RebindGrd2
         Call RebindGrd3
      Else
         MainMode = Initial
      End If
   Else
      MainMode = Initial
      Call ClearData
   End If
   Call SetMode(Me, MainMode)
   Call SetMyMode(MainMode)
   grdData1.enabled = True
   Me.enabled = True
   If cmdAdd.enabled And cmdAdd.Visible Then
      cmdAdd.SetFocus
   End If
   mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายงานความก้าวหน้าของการซ่อมฯ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DelProgReport Then GoTo BEFORE_EXIT
   MainMode = Initial
   Call ClearData
   Call SetMode(Me, MainMode)
   Call SetMyMode(MainMode)
   mLock.UnlockUI
   If cmdAdd.enabled Then cmdAdd.SetFocus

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

Private Function DelProgReport() As Boolean
On Error GoTo ErrHandle
Dim mServiceName As String
Dim lngSin As Long
Dim lngSout As Long

   DelProgReport = False
   
   mServiceName = "E4_DelProgReport"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "PROG_REPORT_ID", mPROG_REPORT_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
'   If Not modutil.CallService(gSaSc, mServiceName, lngSin, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DelProgReport = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DelProgReport")
   err.Raise gErrhandler.LastErrNo, "DelProgReport", gErrhandler.LastErrMsg
End Function


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   MainMode = edit
   Call SetMode(Me, MainMode)
   Call SetMyMode(MainMode)
   mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOil_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS416s
Dim MODEL_CODE As String

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS416s
   frm.show vbModal
   If frm.bSelect Then
      txtOilID.Text = frm.Prog_Repair_Code
      txtOil_name.Text = frm.Prog_Repair_Name
   End If
   Unload frm
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOil_Click")
   err.Raise gErrhandler.LastErrNo, "cmdOil_Click", gErrhandler.LastErrMsg
End Sub

Private Function PrintReport(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF404
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   
   Call clsReport.AddParam(mGetProgReportOption, "SERVICE_OPTION")
   Call clsReport.AddParam(Trim$(mskDate(0).Text), "REPORT_DATE")
   Call clsReport.AddParam(mPROG_REPORT_ID, "PROG_REPORT_ID")
 
   
      
   If Not clsReport.Prints(ErrCode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim ErrCode As Long

   If Not PrintReport(ErrCode) Then GoTo BEFORE_EXIT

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_HeadData Then
      GoTo BEFORE_EXIT:
   End If

   If MainMode = Add Then
      If Not InsProgReport Then
         GoTo BEFORE_EXIT:
      End If
   ElseIf MainMode = edit Then
      If Not UpdProgReport Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
      MainMode = Ready
      Call FillDataGrdData1
      Call SetMode(Me, MainMode)
      Call SetMyMode(MainMode)
      Call RebindGrd2
      Call RebindGrd3
      cmdOil.enabled = False
   End If
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not SearchReport Then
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

Private Function SearchReport() As Boolean
On Error GoTo ErrHandle

   SearchReport = False
   frmEMSS441s.show vbModal
   If frmEMSS441s.Event_Select Then
      mPROG_REPORT_ID = frmEMSS441s.PROG_REPORT_ID
      
      Screen.MousePointer = vbHourglass
      
      If Not GetMainData(CONST_SERVICE_OPTION_SEARCH) Then
         GoTo BEFORE_EXIT
      End If
      MainMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMyMode(MainMode)
      Call FillDataGrdData1
      Call RebindGrd2
      Call RebindGrd3
         
      Screen.MousePointer = vbDefault
   End If
   
   SearchReport = True

BEFORE_EXIT:
   Unload frmEMSS441s
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchReport")
   err.Raise gErrhandler.LastErrNo, "SearchReport", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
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

   frmEMSS441n.show vbModal
   If frmEMSS441n.Event_Select Then
      MainMode = Add
      mskDate(0).Text = frmEMSS441n.SelDate
      txtPeriod.Text = GetPeriod(mskDate(0).Text)
      mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtFromDesc.Text = gUser.ORG_NAME
      
      txtRemark.Text = ""
      cboReportName.Text = ""
      mskDate(2).Text = gConstMskDate
      
      mLock.LockUI
      If Not GetDataForMake Then
         MainMode = Initial
         mskDate(0).Text = gConstMskDate
         txtPeriod.Text = ""
         Call SetMode(Me, MainMode)
         Call SetMyMode(MainMode)
         Call ClearData
         Unload frmEMSS441n
         GoTo BEFORE_EXIT:
      End If
      Call FillDataGrdData1
      If mCArray1.ItemCount > 1 Then
         grdData1.row = mCArray1.ItemCount
         grdData1.row = 1
      End If
      Call RebindGrd2
      Call RebindGrd3
      Call SetMode(Me, MainMode)
      Call SetMyMode(MainMode)
   End If
   
BEFORE_EXIT:
   Unload frmEMSS441n
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frmEMSS441n
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   
   Call InitForm_Style(Me)
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetMyMode(MainMode)
   
'   *********InitGrid********
   Call InitGrdData1
   Call InitGrdData2
   Call InitGrdData3
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Mask = gConstMachineMask9
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Mask = gConstMachineMask8
      mskMachineID.Text = gConstMachineFormat8
   End If
   
   mskOrgCode.Mask = gConstOrgAddressMask
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtFromDesc.Text = gUser.ORG_NAME
   
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   
   cboReportName.Clone = gCboOfficer
   cboReportName.LockLevel = cbsOffice
    
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetOrgID(code As String, codeSub As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim strServiceName As String

   GetOrgID = False
   
   strServiceName = "E1_GetOrg"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_INT_TYPE", gOrgIntType.Internal) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_CODE", code) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_SUBCODE", codeSub) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then
      GoTo BEFORE_EXIT
   End If
   
If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
'   If Not modutil.CallService(gSaSc, strServiceName, lngSin, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   mOrg_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   txtFromDesc.Text = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   
   GetOrgID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub InitGrdData1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CgrdArray

   Call Grid_Init_Default(grdData1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มซ่อม", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมวันชำรุด", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความก้าวหน้าการซ่อม", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คาดว่าจะซ่อมเสร็จ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบรายงานซ่อม", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการซ่อม", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   m_TotalWidth = 16

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_N_COL_COUNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   grdData1.AllowEdit = False
'   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData1")
   err.Raise gErrhandler.LastErrNo, "InitGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CgrdArray
   
   Set mCArray2_1 = New CgrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบที่ชำรุด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 4

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_Q_COL_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)
   
   Call mCArray2_1.init(CONST_Q_COL_COUNT)

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = False
   
   grdData2.ColumnAutoResize = True
   grdData2.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData2")
   err.Raise gErrhandler.LastErrNo, "InitGrdData2", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData3()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx3 = New CGridEX
   Set mCArray3 = New CgrdArray
   
   Set mCArray3_1 = New CgrdArray

   Call Grid_Init_Default(grdData3, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่พ.1-04", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันออกใบเบิก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 2

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth)
   Call mCArray3.init(CONST_R_COL_COUNT)
   Call mCGridEx3.InitObject(grdData3, mCArray3, , False)
   
   Call mCArray3_1.init(CONST_R_COL_COUNT)

   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = False
   
   grdData3.ColumnAutoResize = True
   grdData3.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData3")
   err.Raise gErrhandler.LastErrNo, "InitGrdData3", gErrhandler.LastErrMsg
End Sub

Private Function GetMainData(GetOption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim change_engine As String
Dim temp As String
Dim selFormatMask As String
Dim Rep_code As String
Dim Rep_name As String
Dim i As Long

   GetMainData = False

   mCArray1.Clear
   mCGridEx1.DataClear
   mCGridEx1.Rebind

   mCArray2.Clear
   mCGridEx2.DataClear
   mCGridEx2.Rebind

   mCArray3.Clear
   mCGridEx3.DataClear
   mCGridEx3.Rebind

   mCArray2_1.Clear
   mCArray3_1.Clear
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   mGetProgReportOption = GetOption '29/4/2004

   'input Data
   If Not modUtil.SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", GetOption) Then GoTo BEFORE_EXIT

   Select Case GetOption
   Case CONST_SERVICE_OPTION_ENTER
      If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not modUtil.SASDAddVar(gSASc, pSASD, "PROG_REPORT_ID", mPROG_REPORT_ID) Then GoTo BEFORE_EXIT
   End Select
   
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_GetProgReport", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   mPROG_REPORT_ID = gSASc.SASDGetValue(rcode, "PROG_REPORT_ID")
   mOrg_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   mskOrgCode.Text = FormatMask(gSASc.SASDGetValue(rcode, "ORG_CODE_SCODE"), gConstOrg)
   txtFromDesc.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")
   temp = gSASc.SASDGetValue(rcode, "REPORT_DATE")
   If Len(temp) > 0 Then
      mskDate(0).Text = UserDateToThai(temp)
   Else
      mskDate(0).Text = gConstMskDate
   End If
   
   txtPeriod.Text = gSASc.SASDGetValue(rcode, "PERIOD")
   cboReportName.Text = gSASc.SASDGetValue(rcode, "REPORTER_NAME")
   temp = gSASc.SASDGetValue(rcode, "REPORTER_DATE")
   If Len(temp) > 0 Then
      mskDate(2).Text = UserDateToThai(temp)
   Else
      mskDate(2).Text = gConstMskDate
   End If
   txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
   txtCreater.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdater.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))

   '***************GrdData1****************
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_N")
   RowCount = val(sData)

   ReDim pData(CONST_N_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_N_NUMBER) = i + 1
      
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      pData(CONST_N_DOH_NO) = FormatMask(gSASc.SASDGetValue(rcode, "DOH_NO" & "[" & i & "]"), selFormatMask)
      
      temp = gSASc.SASDGetValue(rcode, "IN_REPAIR_DATE" & "[" & i & "]")
      If Len(temp) > 0 Then
         pData(CONST_N_IN_REPAIR_DATE) = UserDateToThai(temp)
      Else
         pData(CONST_N_IN_REPAIR_DATE) = ""
      End If
   
      
      pData(CONST_N_SUM_FAIL_DAY) = gSASc.SASDGetValue(rcode, "SUM_REPAIR_DAY" & "[" & i & "]")
      pData(CONST_N_PROG_REPAIR_NAME) = gSASc.SASDGetValue(rcode, "PROG_REPAIR_NAME" & "[" & i & "]")
      temp = gSASc.SASDGetValue(rcode, "EST_FINISH_DATE" & "[" & i & "]")
      If Len(temp) > 0 Then
         pData(CONST_N_EST_FINISH_DATE) = UserDateToThai(temp)
      Else
         pData(CONST_N_EST_FINISH_DATE) = ""
      End If
      
      pData(CONST_N_REPAIR_REQ_DOC_NO) = gSASc.SASDGetValue(rcode, "REPAIR_REQ_DOC_NO" & "[" & i & "]")
      pData(CONST_N_REPAIR_REQ_ID) = gSASc.SASDGetValue(rcode, "N_REPAIR_REQ_ID" & "[" & i & "]")
      pData(CONST_N_DOH_ID) = gSASc.SASDGetValue(rcode, "DOH_ID" & "[" & i & "]")
      pData(CONST_N_EQ_MAKE_CODE) = gSASc.SASDGetValue(rcode, "EQ_MAKE_CODE" & "[" & i & "]")
      pData(CONST_N_EQ_MAKE_NAME) = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME" & "[" & i & "]")
      pData(CONST_N_EQ_MODEL_CODE) = gSASc.SASDGetValue(rcode, "EQ_MODEL_CODE" & "[" & i & "]")
      pData(CONST_N_EQ_MODEL_NAME) = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME" & "[" & i & "]")
      pData(CONST_N_PROG_REPAIR_CODE) = gSASc.SASDGetValue(rcode, "PROG_REPAIR_CODE" & "[" & i & "]")
      pData(CONST_N_REPAIR_TYPE_ID) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_ID" & "[" & i & "]")
      pData(CONST_N_REPAIR_TYPE_CODE) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_CODE" & "[" & i & "]")
      pData(CONST_N_REPAIR_TYPE_NAME) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_NAME" & "[" & i & "]")
      
      
      mCArray1.Add pData
   Next i

   mCGridEx1.Rebind

   '***************GrdData2****************
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_Q")
   RowCount = val(sData)

   ReDim pData(CONST_Q_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_Q_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_CODE" & "[" & i & "]")
      pData(CONST_Q_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_NAME" & "[" & i & "]")
      pData(CONST_Q_REPAIR_REQ_ID) = gSASc.SASDGetValue(rcode, "Q_REPAIR_REQ_ID" & "[" & i & "]")
      pData(CONST_Q_EQ_SYSTEM_ID) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_ID" & "[" & i & "]")
      
      mCArray2_1.Add pData
   Next i

'   mCGridEx2.Rebind

   '***************GrdData3****************
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_R")
   RowCount = val(sData)

   ReDim pData(CONST_R_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_R_PART_REQ_DOC_NO) = gSASc.SASDGetValue(rcode, "PART_REQ_DOC_NO" & "[" & i & "]")
      temp = gSASc.SASDGetValue(rcode, "PART_REQ_DOC_DATE" & "[" & i & "]")
      If Len(temp) > 0 Then
         pData(CONST_R_PART_REQ_DOC_DATE) = UserDateToThai(temp)
      Else
         pData(CONST_R_PART_REQ_DOC_DATE) = ""
      End If
      pData(CONST_R_REPAIR_REQ_ID) = gSASc.SASDGetValue(rcode, "R_REPAIR_REQ_ID" & "[" & i & "]")
      pData(CONST_R_PART_REQ_ID) = gSASc.SASDGetValue(rcode, "REPAIR_ORDER_ID" & "[" & i & "]")
      mCArray3_1.Add pData
   Next i

'   mCGridEx3.Rebind

   GetMainData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMainData")
   err.Raise gErrhandler.LastErrNo, "GetMainData", gErrhandler.LastErrMsg
End Function

Private Function GetDataForMake() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim selFormatMask As String
   Dim temp As String
   Dim RowCount As Long

   GetDataForMake = False
   
   strServiceName = "E4_GetProgReportEquip"
   
   mCArray1.Clear
   mCGridEx1.DataClear
   mCGridEx1.Rebind
   
   mCArray2.Clear
   mCGridEx2.DataClear
   mCGridEx2.Rebind
   
   mCArray3.Clear
   mCGridEx3.DataClear
   mCGridEx3.Rebind
   
   mCArray2_1.Clear
   mCArray3_1.Clear

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   '********** สร้างรายงานใหม่ ********
   If Not modUtil.SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "REPORT_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
'   If Not modutil.CallService(gSaSc, strServiceName, lngSin, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   RowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_N"))
   ReDim pData(CONST_N_COL_COUNT - 1) As String

   For i = 1 To RowCount

      lngRow = i - 1

      pData(CONST_N_NUMBER) = CStr(i)
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      pData(CONST_N_DOH_NO) = FormatMask(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow), selFormatMask)
      temp = SASDGetValue_Array(gSASc, lngSout, "IN_REPAIR_DATE", lngRow)
      If Len(temp) > 0 Then
         pData(CONST_N_IN_REPAIR_DATE) = UserDateToThai(temp)
      Else
         pData(CONST_N_IN_REPAIR_DATE) = ""
      End If
      pData(CONST_N_SUM_FAIL_DAY) = SASDGetValue_Array(gSASc, lngSout, "SUM_FAIL_DAY", lngRow)
      pData(CONST_N_PROG_REPAIR_NAME) = SASDGetValue_Array(gSASc, lngSout, "LAST_PROG_REPAIR_NAME", lngRow)
      pData(CONST_N_EST_FINISH_DATE) = ThaiDate(SASDGetValue_Array(gSASc, lngSout, "LAST_EST_FINISH_DATE", lngRow))
      pData(CONST_N_REPAIR_REQ_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_REQ_DOC_NO", lngRow)
      pData(CONST_N_REPAIR_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "N_REPAIR_REQ_ID", lngRow)
      pData(CONST_N_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      pData(CONST_N_EQ_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_CODE", lngRow)
      pData(CONST_N_EQ_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_NAME", lngRow)
      pData(CONST_N_EQ_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_CODE", lngRow)
      pData(CONST_N_EQ_MODEL_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_NAME", lngRow)
      pData(CONST_N_PROG_REPAIR_CODE) = SASDGetValue_Array(gSASc, lngSout, "LAST_PROG_REPAIR_CODE", lngRow)
      pData(CONST_N_REPAIR_TYPE_ID) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_ID", lngRow)
      pData(CONST_N_REPAIR_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_CODE", lngRow)
      pData(CONST_N_REPAIR_TYPE_NAME) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_NAME", lngRow)

      temp = SASDGetValue_Array(gSASc, lngSout, "OUT_REPAIR_DATE", lngRow)
      If Len(temp) > 0 Then
         pData(CONST_N_OUT_REPAIR_DATE) = UserDateToThai(temp)
         If Trim(pData(CONST_N_OUT_REPAIR_DATE)) = mskDate(0).Text Then
           pData(CONST_N_PROG_REPAIR_CODE) = "8"
            pData(CONST_N_PROG_REPAIR_NAME) = "ซ่อมเสร็จ"
         End If
      Else
         pData(CONST_N_OUT_REPAIR_DATE) = ""
      End If
      
      If Not mCArray1.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx1.Rebind
   
    '***************GrdData2****************
   RowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_Q"))
   ReDim pData(CONST_Q_COL_COUNT - 1) As String

   For i = 1 To RowCount
      lngRow = i - 1
      pData(CONST_Q_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE", lngRow)
      pData(CONST_Q_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME", lngRow)
      pData(CONST_Q_REPAIR_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "Q_REPAIR_REQ_ID", lngRow)
      pData(CONST_Q_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID", lngRow)
      
      mCArray2_1.Add pData
   Next i

'   mCGridEx2.Rebind

   '***************GrdData3****************
   RowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_R"))
   ReDim pData(CONST_R_COL_COUNT - 1) As String

   For i = 1 To RowCount
      lngRow = i - 1
      pData(CONST_R_PART_REQ_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "PART_REQ_DOC_NO", lngRow)
      temp = SASDGetValue_Array(gSASc, lngSout, "PART_REQ_DOC_DATE", lngRow)
      If Len(temp) > 0 Then
         pData(CONST_R_PART_REQ_DOC_DATE) = UserDateToThai(temp)
      Else
         pData(CONST_R_PART_REQ_DOC_DATE) = ""
      End If
      pData(CONST_R_REPAIR_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "R_REPAIR_REQ_ID", lngRow)
      pData(CONST_R_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_REQ_ID", lngRow)
      mCArray3_1.Add pData
   Next i

'   mCGridEx3.Rebind


   GetDataForMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataForMake")
   err.Raise gErrhandler.LastErrNo, "GetDataForMake", gErrhandler.LastErrMsg
End Function

Private Sub SetMyMode(pMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case pMode
   Case Enum_ScrMode.Add
      txtOilID.Locked = False
      cmdOil.enabled = True
      mskDate(1).enabled = True
      cmdDate(1).enabled = True
      cmdAddRec.enabled = True
      txtRemark.Locked = False
      cboReportName.Locked = False
      mskDate(2).enabled = True
      cmdDate(2).enabled = True
      grdData1.enabled = True
      grdData2.enabled = False
      grdData3.enabled = False
   Case Enum_ScrMode.edit
      txtOilID.Locked = False
      cmdOil.enabled = True
      mskDate(1).enabled = True
      cmdDate(1).enabled = True
      cmdAddRec.enabled = True
      txtRemark.Locked = False
      cboReportName.Locked = False
      mskDate(2).enabled = True
      cmdDate(2).enabled = True
      grdData1.enabled = True
      grdData2.enabled = False
      grdData3.enabled = False
   Case Enum_ScrMode.Initial
      txtOilID.Locked = True
      cmdOil.enabled = False
      mskDate(1).enabled = False
      cmdDate(1).enabled = False
      cmdAddRec.enabled = False
      txtRemark.Locked = True
      cboReportName.Locked = True
      mskDate(2).enabled = False
      cmdDate(2).enabled = False
      grdData1.enabled = True
      grdData2.enabled = True
      grdData3.enabled = True
   Case Enum_ScrMode.Ready
      txtOilID.Locked = True
      cmdOil.enabled = False
      mskDate(1).enabled = False
      cmdDate(1).enabled = False
      cmdAddRec.enabled = False
      txtRemark.Locked = True
      cboReportName.Locked = True
      mskDate(2).enabled = False
      cmdDate(2).enabled = False
      grdData1.enabled = True
      grdData2.enabled = True
      grdData3.enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMyMode")
   err.Raise gErrhandler.LastErrNo, "SetMyMode", gErrhandler.LastErrMsg
End Sub

Private Sub FillDataGrdData1()
On Error GoTo ErrHandle
Dim temp As String

   If mCArray1.ItemCount > 0 Then
      mREPAIR_REQ_ID = Trim$(mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_REPAIR_REQ_ID))
      mskMachineID.Text = mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_DOH_NO)
      txtMake_Name.Text = mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_MAKE_NAME)
      txtModel_Name.Text = mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_MODEL_NAME)
      txtRepair_type_name.Text = mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_REPAIR_TYPE_NAME)
      txtOilID.Text = mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_PROG_REPAIR_CODE)
      txtOil_name.Text = mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_PROG_REPAIR_NAME)
      temp = mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_EST_FINISH_DATE)
      If Len(Trim$(temp)) > 0 Then
         mskDate(1).Text = temp
      Else
         mskDate(1).Text = gConstMskDate
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData1")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS441 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub grdData1_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Call FillDataGrdData1
'   Call RebindGrd2
'   Call RebindGrd3
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "grdData1_RowColChange")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
      End If
   Next obj
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Text = gConstMachineFormat8
   End If
   
   mskOrgCode.Text = gConstOrgAddressFormat
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskDate(2).Text = gConstMskDate
   
   mCGridEx1.DataClear
   grdData1.Rebind
   
   mCGridEx2.DataClear
   grdData2.Rebind
   
   mCGridEx3.DataClear
   grdData3.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Function InsProgReport() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim rcode As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sRepair_req_id As String
Dim sProg_repair_code As String
Dim sFinish As String
Dim i As Long
Dim RowCount As Long

   InsProgReport = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORTER_NAME", Trim$(cboReportName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If mskDate(2).Text <> gConstMskDate Then
      If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORTER_DATE", DateDMY2YMD(Trim$(mskDate(2).Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORTER_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not modUtil.SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.Data(i, CONST_N_NUMBER))) <> 0 Then

         sRepair_req_id = Trim$(mCArray1.Data(i, CONST_N_REPAIR_REQ_ID))
         sProg_repair_code = Trim$(mCArray1.Data(i, CONST_N_PROG_REPAIR_CODE))
         If Trim$(mCArray1.Data(i, CONST_N_EST_FINISH_DATE)) <> "" Then
            sFinish = DateDMY2YMD(Trim$(mCArray1.Data(i, CONST_N_EST_FINISH_DATE)))
         Else
            sFinish = ""
         End If
         If Not modUtil.SASDAddVar_Array(gSASc, pSASD, "REPAIR_REQ_ID", sRepair_req_id, RowCount) Then GoTo BEFORE_EXIT
         If Not modUtil.SASDAddVar_Array(gSASc, pSASD, "PROG_REPAIR_CODE", sProg_repair_code, RowCount) Then GoTo BEFORE_EXIT
         If Not modUtil.SASDAddVar_Array(gSASc, pSASD, "EST_FINISH_DATE", sFinish, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not modUtil.SASDAddVar(gSASc, pSASD, "ROWCOUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E4_InsProgReport", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   InsProgReport = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsProgReport")
   err.Raise gErrhandler.LastErrNo, "InsProgReport", gErrhandler.LastErrMsg
End Function

Private Function UpdProgReport() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim rcode As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sRepair_req_id As String
Dim sProg_repair_code As String
Dim sFinish As String
Dim i As Long
Dim RowCount As Long

   UpdProgReport = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "PROG_REPORT_ID", mPROG_REPORT_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORTER_NAME", Trim$(cboReportName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If mskDate(2).Text <> gConstMskDate Then
      If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORTER_DATE", DateDMY2YMD(Trim$(mskDate(2).Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not modUtil.SASDAddVar(gSASc, pSASD, "REPORTER_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not modUtil.SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.Data(i, CONST_N_NUMBER))) <> 0 Then

         sRepair_req_id = Trim$(mCArray1.Data(i, CONST_N_REPAIR_REQ_ID))
         sProg_repair_code = Trim$(mCArray1.Data(i, CONST_N_PROG_REPAIR_CODE))
         If Trim$(mCArray1.Data(i, CONST_N_EST_FINISH_DATE)) <> "" Then
            sFinish = DateDMY2YMD(Trim$(mCArray1.Data(i, CONST_N_EST_FINISH_DATE)))
         Else
            sFinish = ""
         End If
         If Not modUtil.SASDAddVar_Array(gSASc, pSASD, "REPAIR_REQ_ID", sRepair_req_id, RowCount) Then GoTo BEFORE_EXIT
         If Not modUtil.SASDAddVar_Array(gSASc, pSASD, "PROG_REPAIR_CODE", sProg_repair_code, RowCount) Then GoTo BEFORE_EXIT
         If Not modUtil.SASDAddVar_Array(gSASc, pSASD, "EST_FINISH_DATE", sFinish, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not modUtil.SASDAddVar(gSASc, pSASD, "ROWCOUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E4_UpdProgReport", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   UpdProgReport = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdProgReport")
   err.Raise gErrhandler.LastErrNo, "UpdProgReport", gErrhandler.LastErrMsg
End Function

Private Sub grdData1_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData1.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call FillDataGrdData1
   Call RebindGrd2
   Call RebindGrd3
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOilID_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOil_name.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_Id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RebindGrd2()
On Error GoTo ErrHandle
Dim temp_id As String
Dim pData(CONST_Q_COL_COUNT) As String
Dim i As Long

   mCArray2.Clear
'   mCGridEx2.DataClear
   mCGridEx2.Rebind
   
   temp_id = Trim$(mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_REPAIR_REQ_ID))
   
   For i = 1 To mCArray2_1.ItemCount
      If temp_id = Trim$(mCArray2_1.Data(i, CONST_Q_REPAIR_REQ_ID)) Then
         pData(CONST_Q_EQ_SYSTEM_CODE) = Trim$(mCArray2_1.Data(i, CONST_Q_EQ_SYSTEM_CODE))
         pData(CONST_Q_EQ_SYSTEM_NAME) = Trim$(mCArray2_1.Data(i, CONST_Q_EQ_SYSTEM_NAME))
         pData(CONST_Q_REPAIR_REQ_ID) = Trim$(mCArray2_1.Data(i, CONST_Q_REPAIR_REQ_ID))
         pData(CONST_Q_EQ_SYSTEM_ID) = Trim$(mCArray2_1.Data(i, CONST_Q_EQ_SYSTEM_ID))
         mCArray2.Add pData
      End If
   Next i
   mCGridEx2.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RebindGrd2")
   err.Raise gErrhandler.LastErrNo, "RebindGrd2", gErrhandler.LastErrMsg
End Sub

Private Sub RebindGrd3()
On Error GoTo ErrHandle
Dim temp_id As String
Dim pData(CONST_R_COL_COUNT) As String
Dim i As Long

   mCArray3.Clear
'   mCGridEx3.DataClear
   mCGridEx3.Rebind
   
   temp_id = Trim$(mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_N_REPAIR_REQ_ID))
   
   For i = 1 To mCArray3_1.ItemCount
      If temp_id = Trim$(mCArray3_1.Data(i, CONST_R_REPAIR_REQ_ID)) Then
         pData(CONST_R_PART_REQ_DOC_NO) = Trim$(mCArray3_1.Data(i, CONST_R_PART_REQ_DOC_NO))
         pData(CONST_R_PART_REQ_DOC_DATE) = Trim$(mCArray3_1.Data(i, CONST_R_PART_REQ_DOC_DATE))
         pData(CONST_R_REPAIR_REQ_ID) = Trim$(mCArray3_1.Data(i, CONST_R_REPAIR_REQ_ID))
         pData(CONST_R_PART_REQ_ID) = Trim$(mCArray3_1.Data(i, CONST_R_PART_REQ_ID))
         mCArray3.Add pData
      End If
   Next i
   mCGridEx3.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RebindGrd3")
   err.Raise gErrhandler.LastErrNo, "RebindGrd3", gErrhandler.LastErrMsg
End Sub

Private Sub txtOilID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOilID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOilID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOilID_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not GetProgRepair() Then
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetProgRepair() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetProgRepair = False
   
   strServiceName = "E4_GetProgRepair"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "PROG_REPAIR_CODE", Trim$(txtOilID.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "รหัสความก้าวหน้าการซ่อม") Then
      GoTo BEFORE_EXIT
   End If

   txtOilID.Text = gSASc.SASDGetValue(lngSout, "PROG_REPAIR_CODE")
   txtOil_name.Text = gSASc.SASDGetValue(lngSout, "PROG_REPAIR_NAME")
   
   GetProgRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetProgRepair")
   err.Raise gErrhandler.LastErrNo, "GetProgRepair", gErrhandler.LastErrMsg
End Function
