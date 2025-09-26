VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS863 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8790
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8790
   ScaleWidth      =   12015
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   30
      TabIndex        =   31
      Top             =   -90
      Width           =   11610
      Begin VB.Frame frabutt 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "&H00E0E0E0&"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2040
         Left            =   30
         TabIndex        =   43
         Top             =   120
         Width           =   11475
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   7170
            Picture         =   "frmEMSS863.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1125
            Width           =   405
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   345
            Index           =   0
            Left            =   10965
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   120
            Width           =   405
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7170
            Picture         =   "frmEMSS863.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   300
            Width           =   405
         End
         Begin VB.ComboBox cboDis 
            Height          =   315
            Left            =   2055
            TabIndex        =   5
            Top             =   720
            Width           =   2655
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   7170
            Picture         =   "frmEMSS863.frx":0E00
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   720
            Width           =   405
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2055
            TabIndex        =   2
            Top             =   330
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2040
            TabIndex        =   11
            Top             =   1545
            Width           =   6390
            _ExtentX        =   11271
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
         Begin EMS.SmartTextBox txtP126_Doc_No 
            Height          =   315
            Left            =   2055
            TabIndex        =   8
            Top             =   1125
            Width           =   2625
            _ExtentX        =   4630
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   5865
            TabIndex        =   9
            Top             =   1125
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDoc_No 
            Height          =   315
            Left            =   8685
            TabIndex        =   0
            Top             =   135
            Width           =   2250
            _ExtentX        =   3969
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   0
            Left            =   5865
            TabIndex        =   3
            Top             =   315
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   2
            Left            =   5865
            TabIndex        =   6
            Top             =   720
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1290
            TabIndex        =   51
            Top             =   1590
            Width           =   720
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วิธีจำหน่าย  "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1170
            TabIndex        =   50
            Top             =   765
            Width           =   840
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26 "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   4965
            TabIndex        =   49
            Top             =   1185
            Width           =   870
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-26 "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1095
            TabIndex        =   48
            Top             =   1185
            Width           =   915
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึก "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5055
            TabIndex        =   47
            Top             =   360
            Width           =   795
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึก "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   7830
            TabIndex        =   46
            Top             =   180
            Width           =   840
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   660
            TabIndex        =   45
            Top             =   390
            Width           =   1350
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จำหน่าย "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   4920
            TabIndex        =   44
            Top             =   765
            Width           =   930
         End
      End
      Begin VB.Frame fra_User 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   60
         TabIndex        =   34
         Top             =   6180
         Width           =   11415
         Begin EMS.SmartTextBox txtCreate_DateTime 
            Height          =   315
            Left            =   3930
            TabIndex        =   35
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546"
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
         Begin EMS.SmartTextBox txtUpdate_DateTime 
            Height          =   315
            Left            =   9645
            TabIndex        =   36
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546"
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
         Begin EMS.SmartTextBox txtCreate_User 
            Height          =   315
            Left            =   1050
            TabIndex        =   37
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin EMS.SmartTextBox txtUpdate_User 
            Height          =   315
            Left            =   6675
            TabIndex        =   38
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3210
            TabIndex        =   42
            Top             =   105
            Width           =   690
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   540
            TabIndex        =   41
            Top             =   105
            Width           =   480
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6090
            TabIndex        =   40
            Top             =   105
            Width           =   555
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8850
            TabIndex        =   39
            Top             =   105
            Width           =   765
         End
      End
      Begin VB.Frame fra_2 
         BackColor       =   &H00F6CB8E&
         Caption         =   "fra_2"
         Height          =   3855
         Left            =   150
         TabIndex        =   32
         Top             =   2280
         Width           =   11295
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10050
            TabIndex        =   19
            Top             =   3135
            Width           =   1215
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   10050
            TabIndex        =   20
            Top             =   3480
            Width           =   1215
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   10050
            TabIndex        =   18
            Top             =   2790
            Width           =   1215
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2670
            Left            =   30
            TabIndex        =   12
            Top             =   60
            Width           =   11235
            _ExtentX        =   19817
            _ExtentY        =   4710
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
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
            FormatStyle(1)  =   "frmEMSS863.frx":1500
            FormatStyle(2)  =   "frmEMSS863.frx":165C
            FormatStyle(3)  =   "frmEMSS863.frx":170C
            FormatStyle(4)  =   "frmEMSS863.frx":17C0
            FormatStyle(5)  =   "frmEMSS863.frx":1898
            FormatStyle(6)  =   "frmEMSS863.frx":1950
            ImageCount      =   0
            PrinterProperties=   "frmEMSS863.frx":1A30
         End
         Begin EMS.SmartTextBox txtDoh_No 
            Height          =   315
            Left            =   1290
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   2850
            Width           =   1245
            _ExtentX        =   2196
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
         Begin EMS.SmartTextBox txtDoh_Name 
            Height          =   315
            Left            =   2610
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   2850
            Width           =   4335
            _ExtentX        =   7646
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
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1290
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   3240
            Width           =   1245
            _ExtentX        =   2196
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
            Left            =   2610
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   3240
            Width           =   4335
            _ExtentX        =   7646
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   8130
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   2850
            Width           =   1515
            _ExtentX        =   2672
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
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7530
            TabIndex        =   54
            Top             =   2895
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   53
            Top             =   3285
            Width           =   315
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   945
            TabIndex        =   33
            Top             =   2895
            Width           =   300
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   52
         Top             =   6210
         Width           =   11310
      End
      Begin VB.Shape ShapeBackGround 
         BackColor       =   &H00000000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         FillColor       =   &H00F6CB8E&
         FillStyle       =   0  'Solid
         Height          =   3990
         Left            =   60
         Top             =   2190
         Width           =   11415
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   30
      TabIndex        =   30
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3840
         TabIndex        =   24
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8760
         TabIndex        =   27
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2520
         TabIndex        =   23
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1260
         TabIndex        =   22
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   21
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   29
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdConfirm 
         Caption         =   "ยืนยันการรับของ"
         Height          =   375
         Left            =   5175
         TabIndex        =   25
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton CmdCancel_Confirm 
         Caption         =   "ยกเลิกยืนยันการรับของ"
         Height          =   375
         Left            =   6600
         TabIndex        =   26
         Top             =   45
         Width           =   1815
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   28
         Top             =   45
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmEMSS863"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS863"
Private Const SCREEN_ID = "EMSS863"
Private Const TITLE_NAME = "บันทึกข้อมูลการจำหน่ายโดยวิธีอื่น"

Private Const MAIN_WIDTH = 11550
Private Const MAIN_HEIGHT = 6630
Private Const MAIN_TOP = -45
Private Const MAIN_LEFT = 90
'############# command #####################
Private Const FBUTTOM_WIDTH = 11445
Private Const FBUTTOM_HEIGHT = 510
Private Const FBUTTOM_TOP = 6660
Private Const FBUTTOM_LEFT = 90
'############### Shape Back Ground #########
Private Const SHAPE_WIDTH = 11415
Private Const SHAPE_HEIGHT = 3990
Private Const SHAPE_TOP = 2190
Private Const SHAPE_LEFT = 60
'############## TAB CONTROL ################
Private Const TAB_WIDTH = 2580
Private Const TAB_HEIGHT = 375
Private Const TAB_TOP = 2325
Private Const TAB_LEFT = 135

'############# fra_1 fra_2 #####################
Private Const FRA_CONTROL_WIDTH = 11295
Private Const FRA_CONTROL_HEIGHT = 3855
Private Const FRA_CONTROL_TOP = 2280
Private Const FRA_CONTROL_LEFT = 120

Private Const CONST_COL_COUNT = 19
Private Const CONST_NO = 0
Private Const CONST_PART_DISPOSAL_D_ID = 1
Private Const CONST_PART_DISPOSAL_ID = 2
Private Const CONST_JN5_D_ID = 3
Private Const CONST_DOC_NO = 4
Private Const CONST_MAKE_ID = 5
Private Const CONST_MAKE_CODE = 6
Private Const CONST_MAKE_NAME = 7
Private Const CONST_PART_ID = 8
Private Const CONST_PART_CODE = 9
Private Const CONST_PART_NAME = 10
Private Const CONST_QUANTITY = 11
Private Const CONST_UNIT_NAME = 12
Private Const CONST_CURRENT_PRICE = 13
Private Const CONST_LAST_SALES_PRICE = 14
Private Const CONST_PRICE_MIN = 15
Private Const CONST_PRICE_SALES = 16
Private Const CONST_PRICE = 17
Private Const CONST_JN5DOC_DATE = 18
'############# สำหรับ popup จน 5 #####################################
Private Const ACT_CONST_COL_COUNT = 13
Private Const ACT_CONST_SELECT = 0
Private Const ACT_CONST_BUDGET_YEAR = 1
Private Const ACT_CONST_DOC_NO = 2
Private Const ACT_CONST_DOC_DATE = 3
Private Const ACT_CONST_MAKE_CODE = 4
Private Const ACT_CONST_MAKE_NAME = 5
Private Const ACT_CONST_PART_CODE = 6
Private Const ACT_CONST_PART_NAME = 7
Private Const ACT_CONST_QUANTITY = 8
Private Const ACT_CONST_CURRENT_PRICE = 9
Private Const ACT_CONST_LAST_SALES_PRICE = 10
Private Const ACT_CONST_JN5_D_ID = 11
Private Const ACT_CONST_FLAG_HAVE_DIS = 12
Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode
Private mCGridEx  As CGridEX
Private mCArray  As CgrdArray

Private mEDocNo As String
Private Type TypeDisPosal
    DISPOSAL_METHOD_ID As String
    DISPOSAL_METHOD_NAME As String
End Type
Private mArDisPosal() As TypeDisPosal
Private mDisPosalIndex As String  ' เก็บ  current ListIndex ของ วิธีจำหน่าย

Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cboDis_Change()
On Error GoTo ErrHandle

   
   mCArray.Clear
   mCGridEx.Rebind
   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Change")
   Err.Raise gErrhandler.LastErrNo, "cboDis_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboDis_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mCArray.Clear
   mCGridEx.Rebind
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDis_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim i As Long

If cboDis.listindex = -1 Then
   For i = 0 To UBound(mArDisPosal)
      If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(cboDis.Text) Then
         cboDis.listindex = i
         GoTo BEFORE_EXIT
      End If
   Next
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_LostFocus")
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
   mScreenMasterMode.Mode = Add
   mScreenDetailMode.Mode = Initial
   Call mCArray.Clear
   Call mCGridEx.Rebind
   Call bSetUI(mScreenMasterMode.Mode)
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
   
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

Private Sub Case_AddData()
On Error GoTo ErrHandle
   cmdAddDetail.enabled = False
   cmdEditDetail.enabled = True
   cmdDeleteDetail.enabled = True
   'cmdFind(1).enabled = True
   cmdEditDetail.Caption = "บันทึกรายการ"
   cmdDeleteDetail.Caption = "ยกเลิกรายการ"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   Err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'mScreenDetailMode.Mode = Add
'Call ClearData_Detail
'Call Case_AddData
'Call Lock_ForEdit(True, False)
'mLock.UnlockUI
'If cmdFind(1).enabled Then cmdFind(1).SetFocus
'   Call ShowPopUpTime
Call ShowPopUpJN5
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
Private Sub ShowPopUpJN5()
   On Error GoTo ErrHandle
   Dim mArrayAction As CgrdArray
   Dim frm As frmEMSS832
   Set mArrayAction = New CgrdArray
   Call mArrayAction.init(ACT_CONST_COL_COUNT)
   Set frm = New frmEMSS832
   frm.gCase = gConstCasePART
   frm.gORG_ID = gUser.Org_ID
   frm.gService_Option = gConstCaseJN5_FROM_DIS
   If cboDis.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วิธีจำหน่าย "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboDis.SetFocus
      GoTo BEFORE_EXIT
   End If
   frm.gDisposalMethod_Option = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   Set frm.gArrayAction = mCArray
   Set frm.gArrayResult = mArrayAction
   Load frm
   frm.show vbModal
   If frm.gConfirm Then
      If Not MakeAction(mArrayAction) Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      Unload frm
      mCGridEx.Rebind
      grdEX.Row = mCArray.ItemCount
      Call FillData
      mLock.UnlockUI
      If grdEX.enabled Then grdEX.SetFocus
   Else
      Unload frm
   End If
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpJN5")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpJN5", gErrhandler.LastErrMsg
End Sub

Private Function MakeAction(pArrayAction As CgrdArray) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim pData(CONST_COL_COUNT - 1) As String
   Dim iSeqNo As Long, lngCountRow As Long
   MakeAction = False
   lngCountRow = 0
   iSeqNo = mCArray.ItemCount
   For i = 1 To pArrayAction.ItemCount
      If val(pArrayAction.data(i, ACT_CONST_SELECT)) <> 0 Then
         If Trim$(pArrayAction.data(i, ACT_CONST_FLAG_HAVE_DIS)) = "Y" Then
            Call GetResMsg(0, "เลขที่ จน.5 " & Trim$(pArrayAction.data(i, ACT_CONST_DOC_NO)) & " ถูกบันทึกข้อมูลการจำหน่ายโดยวิธีอื่นแล้ว ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mCArray.Clear
            grdEX.Rebind
            GoTo BEFORE_EXIT
         End If
         lngCountRow = lngCountRow + 1
         pData(CONST_NO) = iSeqNo + lngCountRow
         pData(CONST_PART_DISPOSAL_D_ID) = ""
         pData(CONST_PART_DISPOSAL_ID) = ""
         pData(CONST_JN5_D_ID) = Trim$(pArrayAction.data(i, ACT_CONST_JN5_D_ID))
         pData(CONST_DOC_NO) = Trim$(pArrayAction.data(i, ACT_CONST_DOC_NO))
         pData(CONST_JN5DOC_DATE) = Trim$(pArrayAction.data(i, ACT_CONST_DOC_DATE))
         pData(CONST_MAKE_ID) = ""
         pData(CONST_MAKE_CODE) = Trim$(pArrayAction.data(i, ACT_CONST_MAKE_CODE))
         pData(CONST_MAKE_NAME) = Trim$(pArrayAction.data(i, ACT_CONST_MAKE_NAME))
         pData(CONST_PART_CODE) = Trim$(pArrayAction.data(i, ACT_CONST_PART_CODE))
         pData(CONST_PART_NAME) = Trim$(pArrayAction.data(i, ACT_CONST_PART_NAME))
         pData(CONST_QUANTITY) = Format_Number(Trim$(pArrayAction.data(i, ACT_CONST_QUANTITY)), 0, True)
         pData(CONST_CURRENT_PRICE) = Format_Number(Trim$(pArrayAction.data(i, ACT_CONST_CURRENT_PRICE)), 2, True)
         pData(CONST_LAST_SALES_PRICE) = Format_Number(Trim$(pArrayAction.data(i, ACT_CONST_LAST_SALES_PRICE)), 2, True)
         pData(CONST_PRICE_MIN) = "0.00"
         pData(CONST_PRICE_SALES) = "0.00"
         mCArray.Add pData
      End If
   Next
   MakeAction = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeAction")
   Err.Raise gErrhandler.LastErrNo, "MakeAction", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim blnEdit As Boolean
   Dim errcode As Long
   If mScreenMasterMode.Mode = Edit Then blnEdit = True Else blnEdit = False
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtDOC_NO.Text = mEDocNo
      If Not LoadData(errcode, "E", mEDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(errcode)
      Call FillData
      Call CheckNotEditData(blnNotEditData)
   Else
      txtDOC_NO.Text = ""
   End If
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
   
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

Private Sub Chk_Enable_Master(ByVal errcode As Long)
On Error GoTo ErrHandle

If errcode = RET_DATA_NOT_FOUND Then
   cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
   cmdEdit.Visible = False: cmdEdit.enabled = False
   cmdDelete.Visible = False: cmdDelete.enabled = False
   cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdSave.Visible = False: cmdSave.enabled = False
   cmdCancel.Visible = False: cmdCancel.enabled = False
   cmdExit.Visible = True: cmdExit.enabled = True
   cmdConfirm.Visible = False: cmdConfirm.enabled = False
   CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
Else
   cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
   cmdEdit.Visible = True: cmdEdit.enabled = cBoolTag(cmdEdit.tag)     'True
   cmdDelete.Visible = True: cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
   cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdSave.Visible = False: cmdSave.enabled = False
   cmdCancel.Visible = False: cmdCancel.enabled = False
   cmdExit.Visible = True: cmdExit.enabled = True
   cmdConfirm.Visible = True: cmdConfirm.enabled = cBoolTag(cmdConfirm.tag)    'True
   CmdCancel_Confirm.Visible = True: CmdCancel_Confirm.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub CmdCancel_Confirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim blnNotEditData As Boolean
Dim sDocNo As String
Dim errcode As Long
If MsgBox("ต้องการยกเลิกปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
If Not ConfirmToDB("R", "ไม่สามารถยกเลิกปรับปรุงทะเบียนได้") Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDOC_NO.Text)
mScreenMasterMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.Rebind
txtDOC_NO.Text = sDocNo
If Not LoadData(errcode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
Call Chk_Enable_Master(errcode)
Call CheckNotEditData(blnNotEditData)
mLock.UnlockUI
If txtDOC_NO.enabled Then txtDOC_NO.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdCancel_Confirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If MsgBox("ต้องการปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
If Not ConfirmToDB("C", "ไม่สามารถปรับปรุงทะเบียนได้") Then GoTo BEFORE_EXIT
cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
cmdEdit.enabled = False
cmdDelete.enabled = False
cmdExit.enabled = True
cmdConfirm.enabled = False
CmdCancel_Confirm.enabled = cBoolTag(CmdCancel_Confirm.tag)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(MskDate(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
MskDate(Index).SetFocus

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

Private Sub Chk_Enable_Cmd_Detail()
On Error GoTo ErrHandle

cmdAddDetail.enabled = True

If grdEX.ItemCount > 0 Then
   cmdEditDetail.enabled = True
   cmdDeleteDetail.enabled = True
Else
   cmdEditDetail.enabled = False
   cmdDeleteDetail.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd_Detail")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMasterMode.Mode = Initial
mScreenDetailMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.Rebind
txtDOC_NO.Text = ""
mLock.UnlockUI
If txtDOC_NO.enabled Then txtDOC_NO.SetFocus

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim iRow As Long

'************** Mode add **********
If mScreenDetailMode.Mode = Add Then
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call ClearData_Detail
   Call FillData
   cmdSave.enabled = True
   cmdCancel.enabled = True
   mScreenDetailMode.Mode = Initial
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

'************** Mode Delete **********
If grdEX.Row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.Row
      If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกล " & txtDoh_No.Text & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount <> 0 Then
           grdEX.Row = iRow
         End If
         Call Chk_Enable_Cmd_Detail
         Call FillData
         mLock.UnlockUI
         If grdEX.enabled Then grdEX.SetFocus
   End If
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

Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

For i = 1 To mCArray.ItemCount
   mCArray.data(i, CONST_NO) = i
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Edit
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call Chk_Enable_Cmd_Detail
   Call FillData
   mEDocNo = Trim$(txtDOC_NO.Text)
   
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

Private Sub FillData()
On Error GoTo ErrHandle
Dim sMachine As String, sMachineID As String

If mCArray.ItemCount > 0 Then
     txtDoh_No.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_CODE))
     txtDoh_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_NAME))
'     sMachine = Trim$(mCArray.Data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO))
'     sMachineID = Trim$(mCArray.Data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID))
'     txtDoh_No.Text = sMachine
'     txtDoh_No.tag = sMachineID
     txtPartCode.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_CODE))
     txtPartName.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_NAME))
     txtQuantity.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_QUANTITY))
'     txtgridRemark.Text = Trim$(mCArray.Data(grdEX.RowIndex(grdEX.Row), CONST_REMARK))
     
     If mScreenMasterMode.Mode <> Initial Then
         Call Lock_ForEdit(True, True, False)
     Else
         Call Lock_ForEdit(False, False)
     End If
Else
     
     Call ClearData_Detail
     If mScreenMasterMode.Mode <> Initial Then
         Call Lock_ForEdit(False, True)
     Else
         Call Lock_ForEdit(False, False)
     End If
       
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
On Error GoTo ErrHandle
txtDoh_No.Text = ""
txtDoh_Name.Text = ""
txtPartCode.Text = ""
txtPartName.Text = ""
txtQuantity.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, Optional ByVal blnFind As Boolean = True)
On Error GoTo ErrHandle

cmdAddDetail.enabled = EnabledCmdAdd
If Not blnLock Then
   cmdDeleteDetail.enabled = False
   cmdEditDetail.enabled = False
   'cmdFind(1).enabled = False
Else
   cmdDeleteDetail.enabled = True
   cmdEditDetail.enabled = True
   'cmdFind(1).enabled = blnFind
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   Err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Validate_Detail = False
Dim dblPrice As Double

If blncmdAdd Then
   If mCArray.FindItem(CONST_PART_CODE, Trim$(txtPartCode.Text)) <> 0 Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขพุสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      'If cmdFind(1).enabled Then cmdFind(1).SetFocus
      GoTo BEFORE_EXIT
   End If
End If


Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Sub cmdEditDetail_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
''************** Mode add **********
'If mScreenDetailMode.Mode = Add Then
'   If Not Validate_Detail(True) Then GoTo BEFORE_EXIT
'   Call Add_Data_To_Grid(True)
'   Call ClearData_Detail
'   mLock.UnlockUI
'   'If cmdFind(1).enabled Then cmdFind(1).SetFocus
'   GoTo BEFORE_EXIT
'End If
''************** Mode Edit **********
'If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
'Call Add_Data_To_Grid(False)
'Call FillData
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

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim pData(CONST_COL_COUNT - 1) As String
   pData(CONST_PART_CODE) = Trim$(txtPartCode.Text)
   pData(CONST_PART_NAME) = Trim$(txtPartName.Text)
   pData(CONST_MAKE_CODE) = txtDoh_No.Text
   pData(CONST_MAKE_NAME) = Trim(txtDoh_Name.Text)
   pData(CONST_QUANTITY) = Trim(txtQuantity.Text)
   If blnAdd Then
      pData(CONST_NO) = grdEX.ItemCount + 1
      pData(CONST_PART_DISPOSAL_D_ID) = ""
      pData(CONST_PART_DISPOSAL_ID) = ""
      mCArray.Add pData
      mCGridEx.Rebind
      grdEX.Row = grdEX.ItemCount
   Else
      iRow = grdEX.Row
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_CODE) = pData(CONST_PART_CODE)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_NAME) = pData(CONST_PART_NAME)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_CODE) = pData(CONST_MAKE_CODE)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_NAME) = pData(CONST_MAKE_NAME)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_QUANTITY) = pData(CONST_QUANTITY)
      mCGridEx.Rebind
      grdEX.Row = iRow
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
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

Private Sub cmdFind_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
      Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
      mLock.UnlockUI
      If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
   End If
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

Private Function ValidateDisPosalMethod() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim sMethod_Name  As String
   ValidateDisPosalMethod = False
   If cboDis.listindex = -1 Then
      sMethod_Name = Trim$(cboDis.Text)
      If Trim$(cboDis.Text) = "" Then
         Call GetResMsg(0, GetMsg(Require_Data_Combo, "วิธีจำหน่ายก่อน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboDis.enabled Then cboDis.SetFocus
         GoTo BEFORE_EXIT
      Else
         If UBound(mArDisPosal) > -1 Then
            For i = 0 To UBound(mArDisPosal)
               If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(sMethod_Name) Then
                  cboDis.listindex = i
                  ValidateDisPosalMethod = True
                  GoTo BEFORE_EXIT
               End If
            Next
         End If
         Call GetResMsg(0, GetMsg(Invalid_Data, "วิธีจำหน่าย", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboDis.enabled Then cboDis.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      cboDis.Text = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_NAME)
   End If
   ValidateDisPosalMethod = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDisPosalMethod")
   Err.Raise gErrhandler.LastErrNo, "ValidateDisPosalMethod", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo()
   On Error GoTo ErrHandle
   Dim blnNotEditData As Boolean
   Dim s_BUDGET_YEAR As String, s_DOC_NO As String
   Dim s_DOC_DATE As String, s_DISPOSAL_ID As String
   Dim s_CREATE_USER As String, s_CREATE_DATETIME As String
   Dim s_UPDATE_USER As String, s_UPDATE_DATETIME As String
   Dim errcode As Long
   Dim FrmPopUp As frmEMSS841
   Set FrmPopUp = New frmEMSS841
   FrmPopUp.gCase = gConstCasePART
   FrmPopUp.gDISPOSAL_METHOD_ID = "0"
   FrmPopUp.gOtherDis = True
   Load FrmPopUp
   FrmPopUp.show vbModal
   If FrmPopUp.gConfirm Then
      s_BUDGET_YEAR = FrmPopUp.gBUDGET_YEAR
      s_DOC_NO = FrmPopUp.gDOC_NO
      s_DOC_DATE = FrmPopUp.gDOC_DATE
      s_DISPOSAL_ID = FrmPopUp.gDISPOSAL_ID
      s_CREATE_USER = FrmPopUp.gCREATE_USER
      s_CREATE_DATETIME = FrmPopUp.gCREATE_DATETIME
      s_UPDATE_USER = FrmPopUp.gUPDATE_USER
      s_UPDATE_DATETIME = FrmPopUp.gUPDATE_DATETIME
      Unload FrmPopUp
      Me.MousePointer = 11
      Screen.MousePointer = 11
      Call bSetUI(mScreenMasterMode.Mode)
      txtDOC_NO.Text = s_DOC_NO
      If Not LoadData(errcode, "S", s_DISPOSAL_ID, blnNotEditData) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(errcode)
      If errcode <> RET_DATA_NOT_FOUND Then
         Call FillData
         txtYear.Text = s_BUDGET_YEAR
         MskDate(0).Text = s_DOC_DATE
         txtDOC_NO.tag = s_DISPOSAL_ID
         txtCreate_User.Text = s_CREATE_USER
         txtCreate_DateTime.Text = s_CREATE_DATETIME
         txtUpdate_User.Text = s_UPDATE_USER
         txtUpdate_DateTime.Text = s_UPDATE_DATETIME
      End If
      Call CheckNotEditData(blnNotEditData)
   Else
      Unload FrmPopUp
   End If
BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub


Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Dim sTempDate1 As String
   Dim sTempDate2 As String
   Validate_Master = False
   If Trim$(txtDOC_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If MskDate(0).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(0).enabled Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(MskDate(0), "วันที่บันทึก", True) Then
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not ValidateDisPosalMethod Then GoTo BEFORE_EXIT
   If MskDate(2).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(2).enabled Then MskDate(2).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date(MskDate(2).Text, True, , "วันที่จำหน่าย", , False) Then
         mLock.UnlockUI
         If MskDate(2).enabled Then MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtP126_DOC_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   If MskDate(1).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(1).enabled Then MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(MskDate(1), "วันที่ พ.1-26", False) Then
         mLock.UnlockUI
         If MskDate(1).enabled Then MskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
      sTempDate1 = DateDMY2YMD(MskDate(1).Text)
      sTempDate1 = Replace(sTempDate1, "-", "")
      
      sTempDate2 = DateDMY2YMD(MskDate(2).Text)
      sTempDate2 = Replace(sTempDate2, "-", "")
      
      If val(sTempDate2) < val(sTempDate1) Then
         Call GetResMsg(0, "วันที่จำหน่ายต้องไม่น้อยกว่าวันที่ พ.1-26", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(2).enabled Then MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
      
   If Not CheckDataInGrid Then GoTo BEFORE_EXIT
   Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function ValidateDisMethodIDinGrid() As Boolean
   On Error GoTo ErrHandle
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDisMethodIDinGrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateDisMethodIDinGrid", gErrhandler.LastErrMsg
End Function


Private Function CheckDataInGrid() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim sTempSaveDate As String
   Dim sTempPayDate As String
   Dim sTempP126Date As String
   Dim sTempJN5Date As String
   CheckDataInGrid = False
   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      sTempSaveDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
      sTempPayDate = Replace(DateDMY2YMD(MskDate(2).Text), "-", "")
      sTempP126Date = Replace(DateDMY2YMD(MskDate(1).Text), "-", "")
      sTempJN5Date = Replace(DateDMY2YMD(mCArray.data(i, CONST_JN5DOC_DATE)), "-", "")
      
      If val(sTempJN5Date) > val(sTempSaveDate) Then
         Call GetResMsg(0, "วันที่บันทึก ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If val(sTempJN5Date) > val(sTempPayDate) Then
         Call GetResMsg(0, "วันที่จำหน่าย ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(2).enabled Then MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If val(sTempJN5Date) > val(sTempP126Date) Then
         Call GetResMsg(0, "วันที่พ.1-26 ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(1).enabled Then MskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   Next
      
   CheckDataInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
   Dim sDocNo As String
   Dim errcode As Long
   Dim blnNotEditData As Boolean
   If Not Validate_Master Then GoTo BEFORE_EXIT
   sDocNo = Trim$(txtDOC_NO.Text)
   If mScreenMasterMode.Mode = Add Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If

   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call mCArray.Clear
   Call mCGridEx.Rebind
   txtDOC_NO.Text = sDocNo
   If Not LoadData(errcode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(errcode)
   Call FillData
   Call CheckNotEditData(blnNotEditData)
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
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
   Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSS863 Is Nothing Then Set frmEMSS863 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   mScreenMasterMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call bSetUI(mScreenMasterMode.Mode)
   Call InitGrid
   If Not LoadData_DisPosal Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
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

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind(0).tag = gE8_CMD_SERACH
   cmdConfirm.tag = gE8_CMD_CONFIRM
   CmdCancel_Confirm.tag = gE8_CMD_CANCEL_CONFIRM
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub SETUI()
   On Error GoTo ErrHandle
   fraMain.Top = MAIN_TOP: fraMain.Width = MAIN_WIDTH
   fraMain.Height = MAIN_HEIGHT: fraMain.Left = MAIN_LEFT
   ShapeBackGround.Top = SHAPE_TOP: ShapeBackGround.Width = SHAPE_WIDTH
   ShapeBackGround.Height = SHAPE_HEIGHT: ShapeBackGround.Left = SHAPE_LEFT
   ShapeBackGround.FillColor = COLOR_TAB_PANEL
   fra_2.BorderStyle = 0: fra_User.BorderStyle = 0
   fra_2.Top = FRA_CONTROL_TOP: fra_2.Width = FRA_CONTROL_WIDTH
   fra_2.Height = FRA_CONTROL_HEIGHT: fra_2.Left = FRA_CONTROL_LEFT
   fra_2.BackColor = COLOR_TAB_PANEL
   fraButtom.Top = FBUTTOM_TOP: fraButtom.Height = FBUTTOM_HEIGHT
   fraButtom.Width = FBUTTOM_WIDTH: fraButtom.Left = FBUTTOM_LEFT
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_DISPOSAL_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_DISPOSAL_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOC_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งหลังสุด", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเมินราคาขั้นต่ำ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขาย", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ หรือได้มา", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 15
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   grdEX.AllowDelete = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   Dim UI As control
      Select Case enScrMode
         Case Enum_ScrMode.Initial
            cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
            cmdEdit.Visible = False: cmdEdit.enabled = False
            cmdDelete.Visible = False: cmdDelete.enabled = False
            cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
            cmdSave.Visible = False: cmdSave.enabled = False
            cmdCancel.Visible = False: cmdCancel.enabled = False
            cmdExit.Visible = True: cmdExit.enabled = True
            cmdConfirm.Visible = False: cmdConfirm.enabled = False
            CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
            
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                  If UI.Name <> txtDOC_NO.Name Then
                     UI.Locked = True
                     UI.TabStop = False
                     UI.Text = ""
                     UI.tag = ""
                  End If
               ElseIf TypeOf UI Is OptionButton Then
                  UI.enabled = False
               ElseIf TypeOf UI Is ComboBox Then
                  UI.enabled = False
                  UI.listindex = -1
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = False
                  If UI.Name = "MskDate" Then
                     UI.Text = gConstMskDate
                  End If
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.Name = cmdAdd.Name Or UI.Name = cmdSearch.Name Then
                     UI.enabled = cBoolTag(UI.tag)  'True
                  ElseIf UI.Name = cmdExit.Name Then
                     UI.enabled = True
                  ElseIf UI.Name = "cmdFind" Then
                     If UI.Index = 0 Then
                        UI.enabled = cBoolTag(UI.tag)  'True
                     Else
                        UI.enabled = False
                     End If
                  Else
                     UI.enabled = False
                  End If
               End If
            Next
            
         Case Enum_ScrMode.Add
                     
            cmdAdd.Visible = True: cmdAdd.enabled = False
            cmdEdit.Visible = False: cmdEdit.enabled = False
            cmdDelete.Visible = False: cmdDelete.enabled = False
            cmdSearch.Visible = False: cmdSearch.enabled = False
            cmdSave.Visible = True: cmdSave.enabled = True
            cmdCancel.Visible = True: cmdCancel.enabled = True
            cmdExit.Visible = False: cmdExit.enabled = False
            cmdConfirm.Visible = False: cmdConfirm.enabled = False
            CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
            
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                  If UI.Name <> txtCreate_User.Name And UI.Name <> txtCreate_DateTime.Name And _
                     UI.Name <> txtUpdate_User.Name And UI.Name <> txtUpdate_DateTime.Name And _
                     UI.Name <> txtDoh_No.Name And UI.Name <> txtDoh_Name.Name And _
                     UI.Name <> txtPartName.Name And UI.Name <> txtPartCode.Name Then
                        UI.Locked = False
                        UI.TabStop = True
                        UI.Text = ""
                        UI.tag = ""
                        UI.BackColor = COLOR_ENABLED_TEXT
                  Else
                     UI.Locked = True
                     UI.TabStop = False
                     UI.Text = ""
                     UI.tag = ""
                  End If
               ElseIf TypeOf UI Is OptionButton Then
                  UI.enabled = True
               ElseIf TypeOf UI Is ComboBox Then
                  UI.enabled = True
                  UI.listindex = -1
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  If UI.Name = "MskDate" Then
                     UI.enabled = True
                     UI.Text = gConstMskDate
                  End If
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = "cmdDate" Or UI.Name = cmdAddDetail.Name Then
                     UI.enabled = True
                  ElseIf UI.Name = "cmdFind" Then
                     UI.enabled = False
                  Else
                     UI.enabled = False
                  End If
               End If
            Next
            
         Case Enum_ScrMode.Edit
                     
            cmdAdd.Visible = False: cmdAdd.enabled = False
            cmdEdit.Visible = True: cmdEdit.enabled = False
            cmdDelete.Visible = False: cmdDelete.enabled = False
            cmdSearch.Visible = False: cmdSearch.enabled = False
            cmdSave.Visible = True: cmdSave.enabled = True
            cmdCancel.Visible = True: cmdCancel.enabled = True
            cmdExit.Visible = False: cmdExit.enabled = False
            cmdConfirm.Visible = False: cmdConfirm.enabled = False
            CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
            
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                  If UI.Name <> txtCreate_User.Name And UI.Name <> txtCreate_DateTime.Name And _
                     UI.Name <> txtUpdate_User.Name And UI.Name <> txtUpdate_DateTime.Name And _
                     UI.Name <> txtDoh_No.Name And UI.Name <> txtDoh_Name.Name And _
                     UI.Name <> txtPartName.Name And UI.Name <> txtPartCode.Name And UI.Name <> txtYear.Name Then
                     
                        UI.Locked = False
                        UI.TabStop = True
   
                  Else
                     UI.Locked = True
                     UI.TabStop = False
                     UI.BackColor = COLOR_DISABLED_TEXT
                  End If
               ElseIf TypeOf UI Is OptionButton Then
                  UI.enabled = True
               ElseIf TypeOf UI Is ComboBox Then
                  UI.enabled = True
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  If UI.Name = "MskDate" Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = "cmdDate" Or UI.Name = cmdAddDetail.Name Then
                     UI.enabled = True
                  ElseIf UI.Name = "cmdFind" Then
                     If UI.Index = 1 Then
                        UI.enabled = True
                     Else
                        UI.enabled = False
                     End If
                  Else
                     UI.enabled = False
                  End If
               End If
            Next
            
      End Select
      Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub grdEX_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mScreenDetailMode.Mode <> Add Then
      Call FillData
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mScreenDetailMode.Mode <> Add Then
      Call FillData
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
   On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_Change()
   On Error GoTo ErrHandle
   If mScreenMasterMode.Mode = Initial Then
       Call bSetUI(mScreenMasterMode.Mode)
       If mCArray.ItemCount > 0 Then
         Call mCArray.Clear
         Call mCGridEx.Rebind
       End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDOC_NO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckNotEditData(ByVal blnEditData As Boolean)
   On Error GoTo ErrHandle
   If blnEditData Then
      'Call GetResMsg(0, "เครื่องจักรกลถูกจำหน่ายเรียบร้อยแล้ว ไม่สามารถแก้ไขข้อมูลได้", , vbInformation, MSG_TITLE_INFORMATION)
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      cmdExit.enabled = True
      cmdConfirm.enabled = False
      CmdCancel_Confirm.enabled = cBoolTag(CmdCancel_Confirm.tag)     'True
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNotEditData")
   Err.Raise gErrhandler.LastErrNo, "CheckNotEditData", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
   Dim blnNotEditData As Boolean
   Dim sCode As String
   Dim errcode As Long
   If KeyCode = vbKeyReturn Then
      If mScreenMasterMode.Mode = Initial Then
         If Trim$(txtDOC_NO.Text) = "" Then
            'SendKeys "{TAB}"
         Else
            If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
               Call ShowMsgbox_NoPermission(TITLE_NAME)
               GoTo BEFORE_EXIT
            End If
            Call bSetUI(mScreenMasterMode.Mode)
            sCode = Trim$(txtDOC_NO.Text)
            If Not LoadData(errcode, "E", sCode, blnNotEditData) Then GoTo BEFORE_EXIT
               Call Chk_Enable_Master(errcode)
               If errcode <> RET_DATA_NOT_FOUND Then
                  Call FillData
               End If
            Call CheckNotEditData(blnNotEditData)
         End If
      Else
         'SendKeys "{TAB}"
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_Doc_No_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtP126_DOC_NO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_Doc_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReMark_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtREMARK)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReMark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Insert_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim i As Long, lngRowCount As Long
   Dim mServiceName As String
   Dim in_Org_ID As String, in_BUDGET_EQUIP_TYPE As String
   Dim in_DISPOSAL_METHOD_ID As String, in_DOC_NO As String
   Dim in_DOC_DATE As String, in_BUDGET_YEAR As String
   Dim in_P126_DOC_NO As String, in_P126_DOC_DATE As String
   Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
   Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
   Dim in_REMARK As String, in_TOTAL_PRICE As String
   Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
   Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
   Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
   Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
   Dim in_USER_NAME As String, in_DISPOSAL_DATE As String
   Dim in_JN5_D_ID As String, in_DOH_ID As String
   Dim in_JN2_ID As String, in_PRICE_MIN As String
   Dim in_PRICE_SALES As String, in_REMARK_D As String
   Dim sDetailThai As String
   Insert_ToDB = False
   in_Org_ID = gUser.Org_ID
   in_BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   in_DOC_NO = Trim$(txtDOC_NO.Text)
   in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_P126_DOC_NO = Trim$(txtP126_DOC_NO.Text)
   in_REMARK = Trim$(txtREMARK.Text)
   in_TOTAL_PRICE = "0.00"
   in_DISPOSAL_DATE = DateDMY2YMD(MskDate(2).Text)
   If MskDate(1).Text <> gConstMskDate Then
      in_P126_DOC_DATE = DateDMY2YMD(MskDate(1).Text)
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_DOC_NO", in_P126_DOC_NO) Then GoTo BEFORE_EXIT
   If Trim$(in_P126_DOC_DATE) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "TOTAL_PRICE", in_TOTAL_PRICE) Then GoTo BEFORE_EXIT
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
      in_JN5_D_ID = Trim$(mCArray.data(i, CONST_JN5_D_ID))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_D_ID", in_JN5_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   mServiceName = "E8_InsOtherPartDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DUPLICATE_DATA Then
   
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDetailThai), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      sDetailThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
      If Len(sDetailThai) > 0 Then
         gDetail = sData
         MsgBox sDetailThai, vbExclamation
         GoTo BEFORE_EXIT
      End If
      Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   Insert_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim in_DISPOSAL_ID As String
   Dim in_P126_ID As String
   Dim mServiceName As String
   Delete_ToDB = False
   in_DISPOSAL_ID = Trim$(txtDOC_NO.tag)
   in_P126_ID = Trim$(txtP126_DOC_NO.tag)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
   mServiceName = "E8_DelOtherPartDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Delete_ToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String, sDetailThai As String
   Dim in_DISPOSAL_ID As String, in_BUDGET_EQUIP_TYPE As String
   Dim in_DISPOSAL_METHOD_ID As String, in_DOC_NO As String
   Dim in_DOC_DATE As String, in_BUDGET_YEAR As String
   Dim in_P126_ID As String
   Dim in_P126_DOC_NO As String, in_P126_DOC_DATE As String
   Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
   Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
   Dim in_REMARK As String, in_TOTAL_PRICE As String
   Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
   Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
   Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
   Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
   Dim in_USER_NAME As String, in_DISPOSAL_DATE As String
   Dim in_JN5_D_ID As String, in_DOH_ID As String
   Dim in_JN2_ID As String, in_PRICE_MIN As String
   Dim in_PRICE_SALES As String, in_REMARK_D As String
   Dim i As Long, lngRowCount As Long
   Dim mServiceName As String
   Update_ToDB = False
   in_DISPOSAL_ID = Trim$(txtDOC_NO.tag)
   in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   in_DOC_NO = Trim$(txtDOC_NO.Text)
   in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_P126_ID = txtP126_DOC_NO.tag
   in_P126_DOC_NO = Trim$(txtP126_DOC_NO.Text)
   in_REMARK = Trim$(txtREMARK.Text)
   in_TOTAL_PRICE = "0.00"
   in_DISPOSAL_DATE = DateDMY2YMD(MskDate(2).Text)
   If MskDate(1).Text <> gConstMskDate Then
      in_P126_DOC_DATE = DateDMY2YMD(MskDate(1).Text)
   End If
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_DOC_NO", in_P126_DOC_NO) Then GoTo BEFORE_EXIT
   If MskDate(1).Text <> gConstMskDate Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "TOTAL_PRICE", in_TOTAL_PRICE) Then GoTo BEFORE_EXIT
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
      in_JN5_D_ID = Trim$(mCArray.data(i, CONST_JN5_D_ID))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_D_ID", in_JN5_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   mServiceName = "E8_UpdOtherPartDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Update_ToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByRef errcode As Long, ByVal sServiceType As String, ByVal sCode As String, ByRef blnNotEdit As Boolean) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim sFlag As String, sMskDate As String
   Dim sUsrCreate As String, sUsrCreateDate As String
   Dim sUsrUpdate As String, sUsrUpdateDate As String
   Dim mServiceName As String
   Dim sMethodID As String, sMethodName As String
   Dim sEQ_STATUS As String, sDISPOSAL_DATE As String
   Dim sDOC_STATUS As String
   Dim i As Long
   LoadData = False
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
   If sServiceType = "S" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", "0") Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_GetOtherPartDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      LoadData = True
      errcode = RET_DATA_NOT_FOUND
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sDOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   If sDOC_STATUS = "C" Then
      blnNotEdit = True
   End If
   sMethodID = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_ID")
   sMethodName = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_NAME")
   Call SetMethod(sMethodID, sMethodName)
   txtDOC_NO.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   txtDOC_NO.tag = SASDGetValue(gSaSc, rcode, "PART_DISPOSAL_ID")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   sMskDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   If sMskDate <> "" Then
      MskDate(0).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(0).Text = gConstMskDate
   End If
   sMskDate = SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE")
   If sMskDate <> "" Then
      MskDate(2).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(2).Text = gConstMskDate
   End If
   txtP126_DOC_NO.tag = SASDGetValue(gSaSc, rcode, "P126_ID")
   txtP126_DOC_NO.Text = SASDGetValue(gSaSc, rcode, "P126_DOC_NO")
   sMskDate = SASDGetValue(gSaSc, rcode, "P126_DOC_DATE")
   If sMskDate <> "" Then
      MskDate(1).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(1).Text = gConstMskDate
   End If
   txtREMARK.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   
   sUsrCreate = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   sUsrCreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   sUsrUpdate = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   
   txtCreate_User.Text = sUsrCreate
   txtCreate_DateTime.Text = ThaiDate(sUsrCreateDate)
   txtUpdate_User.Text = sUsrUpdate
   txtUpdate_DateTime.Text = ThaiDate(sUsrUpdateDate)
   
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To Rowcount - 1
      pData(CONST_NO) = i + 1
      pData(CONST_PART_DISPOSAL_D_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_DISPOSAL_D_ID", i)
      pData(CONST_PART_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_DISPOSAL_ID", i)
      pData(CONST_JN5_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN5_D_ID", i)
      pData(CONST_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
      pData(CONST_JN5DOC_DATE) = SASDGetValue_Array(gSaSc, rcode, "JN5DOC_DATE", i)
      If pData(CONST_JN5DOC_DATE) <> "" Then
         pData(CONST_JN5DOC_DATE) = ThaiDate(pData(CONST_JN5DOC_DATE))
      End If
      pData(CONST_MAKE_ID) = SASDGetValue_Array(gSaSc, rcode, "MAKE_ID", i)
      pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSaSc, rcode, "MAKE_CODE", i)
      pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSaSc, rcode, "MAKE_NAME", i)
      pData(CONST_PART_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_ID", i)
      pData(CONST_PART_CODE) = SASDGetValue_Array(gSaSc, rcode, "PART_CODE", i)
      pData(CONST_PART_NAME) = SASDGetValue_Array(gSaSc, rcode, "PART_NAME", i)
      pData(CONST_QUANTITY) = SASDGetValue_Array(gSaSc, rcode, "QUANTITY", i)
      pData(CONST_UNIT_NAME) = SASDGetValue_Array(gSaSc, rcode, "UNIT_NAME", i)
      pData(CONST_CURRENT_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "CURRENT_PRICE", i), 2, True)
      pData(CONST_LAST_SALES_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "LAST_SALES_PRICE", i), 2, True)
      pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_MIN", i), 2, True)
      pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_SALES", i), 2, True)
      pData(CONST_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE", i), 2, True)
      mCArray.Add pData
   Next
   mCGridEx.Rebind
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetMethod(ByVal sMethodID As String, ByVal sMethodName As String)
   On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To UBound(mArDisPosal)
      If Trim$(mArDisPosal(i).DISPOSAL_METHOD_ID) = Trim$(sMethodID) Then
         cboDis.listindex = i
         Exit Sub
      End If
   Next
   cboDis.Text = sMethodName
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMethod")
   Err.Raise gErrhandler.LastErrNo, "SetMethod", gErrhandler.LastErrMsg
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

Private Function LoadData_DisPosal() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim mServiceName As String, sName As String
   Dim pData() As String
   Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
   Dim i As Long
   LoadData_DisPosal = False
   blnFlag = False
   cboDis.Clear
   sName = "วิธีจำหน่าย"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   mServiceName = "E8_LstDisposalMethod"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(2) As String
   ReDim mArDisPosal(0) As TypeDisPosal
   For i = 0 To Rowcount - 1
      pData(0) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_ID" & "[" & i & "]")
      pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
      
      If Trim$(pData(2)) = FLAG_Y And val(pData(0)) <> val(gConstDISPOSAL_METHOD_ID_1) Then
         If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
            ReDim Preserve mArDisPosal(UBound(mArDisPosal) + 1) As TypeDisPosal
         End If
         
         pData(1) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_NAME" & "[" & i & "]")
         mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_ID = pData(0)
         mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME = pData(1)
         cboDis.AddItem mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME, UBound(mArDisPosal)
         blnFlag = True
      End If
   Next
   If Not blnFlag Then
      Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   LoadData_DisPosal = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_DisPosal")
   Err.Raise gErrhandler.LastErrNo, "LoadData_DisPosal", gErrhandler.LastErrMsg
End Function

Private Function ConfirmToDB(ByVal sServiceOpt As String, ByVal sMsg As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long, lngCount As Long
   Dim in_DISPOSAL_ID As String
   Dim in_P126_ID As String
   Dim sData As String
   Dim sThaiDetail As String
   Dim mServiceName As String
   ConfirmToDB = False
   sMsg = "ไม่สามารถปรับปรุงทะเบียนได้"
   in_DISPOSAL_ID = Trim$(txtDOC_NO.tag)
   in_P126_ID = Trim$(txtP126_DOC_NO.tag)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOpt) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
   mServiceName = "E8_ConfPartStatus"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_DUPLICATE_DATA Then '/* เครื่องจักรกลไม่อยู่ในสถานะอนุมัติจำหน่าย */
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      If Trim$(sThaiDetail) <> "" Then
         sMsg = sMsg & "เนื่องจาก " & vbNewLine & "เครื่องจักรกล " & Format_Machine(sThaiDetail, True)
         sMsg = sMsg & " ไม่อยู่ในสถานะอนุมัติแทงจำหน่าย"
      End If
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      If Trim$(sThaiDetail) <> "" Then
         sMsg = sMsg & "เนื่องจาก " & sThaiDetail
      End If
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
ConfirmToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmToDB")
   Err.Raise gErrhandler.LastErrNo, "ConfirmToDB", gErrhandler.LastErrMsg
End Function
