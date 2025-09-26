VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS317 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS317.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   1320
      TabIndex        =   5
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   2550
      TabIndex        =   6
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9240
      TabIndex        =   7
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   6495
      Left            =   120
      TabIndex        =   10
      Top             =   0
      Width           =   11535
      Begin GridEX20.GridEX grdData 
         Height          =   2895
         Left            =   150
         TabIndex        =   40
         Top             =   1380
         Width           =   11055
         _ExtentX        =   19500
         _ExtentY        =   5106
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         ForeColorInfoText=   8421504
         BackColorInfoText=   14737632
         ForeColorHeader =   0
         GroupByBoxVisible=   0   'False
         BackColorGBBox  =   8421504
         BackColorHeader =   14737632
         DataMode        =   99
         GridLinesColor  =   8421504
         BackColorBkg    =   16777215
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS317.frx":0005
         FormatStyle(2)  =   "frmEMSS317.frx":00E5
         FormatStyle(3)  =   "frmEMSS317.frx":021D
         FormatStyle(4)  =   "frmEMSS317.frx":02CD
         FormatStyle(5)  =   "frmEMSS317.frx":0381
         FormatStyle(6)  =   "frmEMSS317.frx":0435
         ImageCount      =   0
         PrinterProperties=   "frmEMSS317.frx":04ED
      End
      Begin EMS.SmartTextBox txtUpdateDatetime 
         Height          =   315
         Left            =   9300
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1905
         _ExtentX        =   3360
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
         Left            =   6450
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   6060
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
         Left            =   3330
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1905
         _ExtentX        =   3360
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
         Left            =   720
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   6060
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
      Begin VB.Frame fraDetail 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1575
         Left            =   120
         TabIndex        =   25
         Top             =   4320
         Width           =   11085
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   9030
            TabIndex        =   3
            Top             =   1020
            Width           =   1245
         End
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1530
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1530
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   660
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   2790
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   300
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   3150
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   660
            Width           =   5835
            _ExtentX        =   10292
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtUnitShortName2 
            Height          =   315
            Left            =   1530
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   1020
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtMapQTY 
            Height          =   315
            Left            =   6690
            TabIndex        =   2
            Top             =   1020
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   8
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
         Begin EMS.SmartTextBox txtPartTypeCode 
            Height          =   315
            Left            =   6690
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   300
            Width           =   975
            _ExtentX        =   1720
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
         Begin EMS.SmartTextBox txtPartTypeName 
            Height          =   315
            Left            =   7710
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   300
            Width           =   2655
            _ExtentX        =   4683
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
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6060
            TabIndex        =   38
            Top             =   360
            Width           =   555
         End
         Begin VB.Label lblUnitShortName2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   36
            Top             =   1080
            Width           =   645
         End
         Begin VB.Label lblMapQTY 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนตามหน่วยนับของชนิดน้ำมัน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4200
            TabIndex        =   35
            Top             =   1080
            Width           =   2430
         End
         Begin VB.Label lblMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1125
            TabIndex        =   31
            Top             =   360
            Width           =   300
         End
         Begin VB.Label lblPart 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   465
            TabIndex        =   30
            Top             =   720
            Width           =   960
         End
      End
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   1335
         Left            =   150
         TabIndex        =   11
         Top             =   0
         Width           =   11295
         Begin VB.CommandButton cmdPetrolGradeCode 
            Caption         =   "..."
            Height          =   300
            Left            =   3540
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   210
            Width           =   315
         End
         Begin EMS.SmartTextBox txtPetrolGradeCode 
            Height          =   315
            Left            =   1470
            TabIndex        =   0
            Top             =   210
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1470
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   930
            Width           =   8835
            _ExtentX        =   15584
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtUnitShortName1 
            Height          =   315
            Left            =   5070
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   570
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtPetrolGradeDesc 
            Height          =   315
            Left            =   5070
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   210
            Width           =   5235
            _ExtentX        =   9234
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtGroup 
            Height          =   315
            Left            =   1470
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   570
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มน้ำมัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   675
            TabIndex        =   41
            Top             =   630
            Width           =   720
         End
         Begin VB.Label lblPetrolGradeDesc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อชนิดน้ำมัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4050
            TabIndex        =   33
            Top             =   270
            Width           =   945
         End
         Begin VB.Label lblUnitShortName1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4350
            TabIndex        =   22
            Top             =   630
            Width           =   645
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   21
            Top             =   990
            Width           =   675
         End
         Begin VB.Label lblPetrolGradeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสชนิดน้ำมัน"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   360
            TabIndex        =   20
            Top             =   270
            Width           =   1035
         End
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5640
         TabIndex        =   19
         Top             =   6120
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8130
         TabIndex        =   18
         Top             =   6120
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   2460
         TabIndex        =   17
         Top             =   6120
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   6120
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   9
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   8
      Top             =   6600
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS317"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS317"
Private Const FORM_TITLE = "กำหนดข้อมูลการ Mapping น้ำมันหล่อลื่น"
Private Const SCREEN_ID = "EMSS317"

Private Const CONST_COL_COUNT = 23

Private Const CONST_ORDER = 0
Private Const CONST_MAKE_ID = 1
Private Const CONST_MAKE_CODE = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_PART_ID = 4
Private Const CONST_PART_CODE = 5
Private Const CONST_PART_NAME = 6
Private Const CONST_PART_TYPE_ID = 7
Private Const CONST_PART_TYPE_CODE = 8
Private Const CONST_PART_TYPE_NAME = 9
Private Const CONST_UNIT_ID = 10
Private Const CONST_UNIT_CODE = 11
Private Const CONST_UNIT_SHORT_NAME = 12
Private Const CONST_UNIT_NAME = 13
Private Const CONST_PART_SIZE = 14
Private Const CONST_PART_MODEL = 15
Private Const CONST_REMARK = 16
Private Const CONST_PETROL_GRADE_ID = 17
Private Const CONST_MAP_QTY = 18
Private Const CONST_CREATE_USER = 19
Private Const CONST_CREATE_DATETIME = 20
Private Const CONST_UPDATE_USER = 21
Private Const CONST_UPDATE_DATETIME = 22

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mPetrolGradeID As String
Private mPetrolGradeCode As String
Private mMode As Enum_ScrMode
Private mFlagDecimal As Boolean
Private mDecimalDigit As Integer
Private mDotPos As Integer
Private mSplitText() As String
Private mGrdReady As Boolean
Private mFrmReady As Boolean
Private mCurrentKeyCode As Integer
Private mScreenNo As String


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-C"
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPetrolGradeCode.tag = "SEARCH"
   Call InitForm_Style(Me)
   
   cmdAdd.Enabled = False
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
   cmdSave.Visible = False
   cmdCancel.Visible = False
   
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call InitGrdData
   
   txtMapQTY.MaxValue = 100000000000000#
   
BEFORE_EXIT:
   mGrdReady = True
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE
   If Not mFrmReady Then
      txtPetrolGradeCode.SetFocus
      mFrmReady = True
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS317 = Nothing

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
    If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As New frmEMSS317a
   frm.SetPetrolGradeID = mPetrolGradeID
   frm.show vbModal, Me
   
   If frm.GetResultSuccess Then
      Call ListPetrolMap
   End If
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload frm
   Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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
   
   Dim frm As New frmEMSS317b
   frm.SetPetrolGradeID = mPetrolGradeID
   frm.show vbModal, Me
   
    If frm.GetResultSuccess Then
      Call ListPetrolMap
   End If
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload frm
   Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   Dim CurrentRow As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not UpdatePetrolMap Then
      GoTo BEFORE_EXIT
   End If
   
   CurrentRow = grdData.row
   
   Call ListPetrolMap
   
   grdData.row = CurrentRow
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mGrdReady = False
   Unload Me
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectPetrolGrade
   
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

Private Sub cmdPetrolGradeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectPetrolGrade
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolGradeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

'Private Sub txtMapQTY_GotFocus()
'On Error GoTo ErrHandle
'
'      If txtMapQTY.Text = "" Then
'         txtMapQTY.Text = Format(0, "Fixed")
'      End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtMapQTY_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtMapQTY_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'
'   If KeyCode = vbKeyDelete Then
'         mDotPos = InStr(txtMapQTY.Text, ".")
'
'         If mDotPos <> 0 Then
'            mSplitText = Split(txtMapQTY.Text, ".")
'            If mDotPos - txtMapQTY.SelStart = 1 And Len(txtMapQTY.Text) > 17 Then
'               ' check if [Delete] for delete "."  cause integer more than 16 digits  -> cancel KeyDown
'               txtMapQTY.Text = Replace(txtMapQTY.Text, ".", "..")
'               txtMapQTY.SelStart = mDotPos - 1
'               Exit Sub
'            Else
'               mDecimalDigit = Len(mSplitText(1))
'            End If
'         End If
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtMapQTY_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtMapQTY_KeyPress(KeyAscii As Integer)
'On Error GoTo ErrHandle
'
'   mDotPos = InStr(txtMapQTY.Text, ".")
'   mCurrentKeyCode = KeyAscii
'
'   If mDotPos <> 0 Then           ' integer with decimal
'      mSplitText = Split(txtMapQTY.Text, ".")
'
'      If KeyAscii = vbKeyBack Then
'         If txtMapQTY.SelStart = mDotPos And Len(txtMapQTY.Text) > 17 Then
'            ' check if [Backspace] for delete "."  cause integer more than 16 digits  -> cancel KeyPress
'            KeyAscii = 0
'            Exit Sub
'         Else
'            mDecimalDigit = Len(mSplitText(1))
'         End If
'         Exit Sub
'      ElseIf KeyAscii = Asc(".") Then
'         KeyAscii = 0
'         Exit Sub
'      ElseIf txtMapQTY.SelStart < mDotPos And Len(mSplitText(0)) = 16 Then
'         KeyAscii = 0
'         Exit Sub
'      End If
'   Else                                      ' integer without decimal
'      If KeyAscii = vbKeyBack Then
'         Exit Sub
'      ElseIf Not mFlagDecimal And Len(txtMapQTY.Text) = 16 And KeyAscii <> Asc(".") Then
'         KeyAscii = 0
'         Exit Sub
'      ElseIf KeyAscii = Asc(".") And Len(Trim$(txtMapQTY.Text)) = 0 Then
'         KeyAscii = 0
'         Exit Sub
'      End If
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtMapQTY_KeyPress")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtMapQTY_KeyUp(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'
'   mDotPos = InStr(txtMapQTY.Text, ".")
'
'   If mDotPos <> 0 Then
'      mFlagDecimal = True
'      mDecimalDigit = Len(txtMapQTY.Text) - mDotPos
'   Else
'      mFlagDecimal = False
'      mDecimalDigit = 0
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtMapQTY_KeyUp")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtMapQTY_Change()
'On Error GoTo ErrHandle
'
'   Dim currentCursor As Integer
'
'   mDotPos = InStr(txtMapQTY.Text, ".")
'
'   currentCursor = txtMapQTY.SelStart
'   If Len(txtMapQTY.Text) < 4 Then
'      txtMapQTY.Text = Format(txtMapQTY.Text, "Fixed")
'      txtMapQTY.SelStart = 1
'   ElseIf (mCurrentKeyCode = vbKeyBack And mDotPos = currentCursor) Or (mCurrentKeyCode = vbKeyDelete And mDotPos - 1 = currentCursor) Then
'      txtMapQTY.Text = Format(txtMapQTY.Text, "Fixed")
'      txtMapQTY.SelStart = currentCursor
'   ElseIf InStr(txtMapQTY.Text, "0") = 1 And Len(txtMapQTY.Text) > 4 Then
'      txtMapQTY.Text = Format(txtMapQTY.Text, "Fixed")
'      txtMapQTY.SelStart = currentCursor - 1
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtMapQTY_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtPetrolGradeCode_Change()
On Error GoTo ErrHandle
Dim obj As control
   If mMode = Ready Then
      For Each obj In Me
         If TypeOf obj Is SmartTextBox And obj.name <> "txtPetrolGradeCode" Then
            obj.Text = ""
         End If
      Next obj
      
      mCArray.Clear
      mCGridEx.Rebind
      
      mMode = Initial
      Call SetMode(Me, mMode)
      Call SetLocalMode
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then GoTo BEFORE_EXIT
   
   mPetrolGradeCode = txtPetrolGradeCode.Text
   
   If Not GetPetrolGrade Then
      Call ClearData
      GoTo BEFORE_EXIT
   End If
   
   Call ListPetrolMap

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

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      Call ClearSubData
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = mCArray.data(grdData.row, CONST_MAKE_CODE)
   txtMakeName.Text = mCArray.data(grdData.row, CONST_MAKE_NAME)
   txtPartTypeCode.Text = mCArray.data(grdData.row, CONST_PART_TYPE_CODE)
   txtPartTypeName.Text = mCArray.data(grdData.row, CONST_PART_TYPE_NAME)
   txtPartCode.Text = mCArray.data(grdData.row, CONST_PART_CODE)
   txtPartName.Text = mCArray.data(grdData.row, CONST_PART_NAME)
   txtUnitShortName2.Text = mCArray.data(grdData.row, CONST_UNIT_SHORT_NAME)
   
   txtCreateUser.Text = mCArray(grdData.row, CONST_CREATE_USER)
   txtCreateDatetime.Text = mCArray(grdData.row, CONST_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(grdData.row, CONST_UPDATE_USER)
   txtUpdateDatetime.Text = mCArray(grdData.row, CONST_UPDATE_DATETIME)
   
   
   If mCArray.data(grdData.row, CONST_MAP_QTY) <> "" Then
      txtMapQTY.Text = Format(mCArray.data(grdData.row, CONST_MAP_QTY), "Fixed")
   Else
      txtMapQTY.Text = Format(0, "Fixed")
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Function SelectPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strDesc As String
   Dim bSelect As String
   Dim strUnit As String

   SelectPetrolGrade = False

   frmEMSS_307.show vbModal
   bSelect = frmEMSS_307.Selected
   strCode = frmEMSS_307.PetrolGradeCode
   strDesc = frmEMSS_307.PetrolGradeDesc
   strID = frmEMSS_307.PetrolGradeID
   strUnit = frmEMSS_307.UnitShortName
   Unload frmEMSS_307
   
   If bSelect Then
      mPetrolGradeCode = strCode
      Call ListPetrolMap
   End If
   
   SelectPetrolGrade = True

BEFORE_EXIT:
   
   Me.Enabled = True
   If txtPetrolGradeCode.Enabled Then
      txtPetrolGradeCode.SetFocus
   End If

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Sub InitGrdData()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_NAME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนตามหน่วยนับของชนิดน้ำมัน", 9, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CREATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CREATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UPDATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UPDATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True
   
   grdData.FormatStyles.Add("GrdExColor").BackColor = &HD1F1F0
   grdData.Columns(19).CellStyle = "GrdExColor"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Select Case mMode
      Case Initial
         cmdAdd.Visible = False
         lblMapQTY.ForeColor = &H0&
         txtMapQTY.Enabled = False
         cmdEdit.Visible = False
         
      Case Ready
         If mCArray.ItemCount = 0 Then
            cmdDelete.Visible = False
            lblMapQTY.ForeColor = &H0&
            txtMapQTY.Enabled = False
            cmdEdit.Visible = False
         Else
            cmdDelete.Visible = True
            lblMapQTY.ForeColor = &HFF0000
            txtMapQTY.Enabled = True
            cmdEdit.Visible = True
         End If
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function GetPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim blnStatus As Boolean

   GetPetrolGrade = False
   
   strServiceName = "E3_GetPetrolGrade"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", Trim$(txtPetrolGradeCode.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "ชนิดน้ำมัน") Then
      GoTo BEFORE_EXIT
   End If

   GetPetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetModel")
   err.Raise gErrhandler.LastErrNo, "GetModel", gErrhandler.LastErrMsg
End Function

Private Function ListPetrolMap() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   Dim strLike As String
   Dim strT As String
   Dim strD As String

   ListPetrolMap = False
   
   strServiceName = "E3_LstPetrolMap"
   
   mMode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", mPetrolGradeCode) Then
      GoTo BEFORE_EXIT
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   mPetrolGradeID = SASDGetValue(gSASc, lngSout, "PG_ID")
   txtGroup.Text = SASDGetValue(gSASc, lngSout, "GROUP_SHORT_NAME")
   txtPetrolGradeCode.Text = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_CODE")
   txtPetrolGradeDesc.Text = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_DESC")
   txtUnitShortName1.Text = SASDGetValue(gSASc, lngSout, "PG_UNIT_SHORT_NAME")
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "PG_REMARK")
   
   aString(CONST_ORDER) = CStr(i + 1)
   aString(CONST_MAKE_ID) = SASDGetValue(gSASc, lngSout, "MAKE_ID")
   aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(CONST_PART_TYPE_ID) = SASDGetValue(gSASc, lngSout, "PART_TYPE_ID")
   aString(CONST_PART_TYPE_CODE) = SASDGetValue(gSASc, lngSout, "PART_TYPE_CODE")
   aString(CONST_PART_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "PART_TYPE_NAME")
   aString(CONST_UNIT_ID) = SASDGetValue(gSASc, lngSout, "UNIT_ID")
   aString(CONST_UNIT_CODE) = SASDGetValue(gSASc, lngSout, "UNIT_CODE")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_UNIT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_NAME")
   aString(CONST_PART_SIZE) = SASDGetValue(gSASc, lngSout, "PART_SIZE")
   aString(CONST_PART_MODEL) = SASDGetValue(gSASc, lngSout, "PART_MODEL")
   aString(CONST_REMARK) = SASDGetValue(gSASc, lngSout, "REMARK")
   aString(CONST_PETROL_GRADE_ID) = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_ID")
   aString(CONST_MAP_QTY) = SASDGetValue(gSASc, lngSout, "MAP_QTY")
   aString(CONST_CREATE_USER) = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   aString(CONST_CREATE_DATETIME) = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   aString(CONST_UPDATE_USER) = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   aString(CONST_UPDATE_DATETIME) = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   
   For i = 0 To lngRowCount - 1
   
      pData(CONST_ORDER) = CStr(i + 1)
      pData(CONST_MAKE_ID) = GetParam(aString(CONST_MAKE_ID), aStart(CONST_MAKE_ID), aEof(CONST_MAKE_ID))
      pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
      pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))
      pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
      pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
      pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
      pData(CONST_PART_TYPE_ID) = GetParam(aString(CONST_PART_TYPE_ID), aStart(CONST_PART_TYPE_ID), aEof(CONST_PART_TYPE_ID))
      pData(CONST_PART_TYPE_CODE) = GetParam(aString(CONST_PART_TYPE_CODE), aStart(CONST_PART_TYPE_CODE), aEof(CONST_PART_TYPE_CODE))
      pData(CONST_PART_TYPE_NAME) = GetParam(aString(CONST_PART_TYPE_NAME), aStart(CONST_PART_TYPE_NAME), aEof(CONST_PART_TYPE_NAME))
      pData(CONST_UNIT_ID) = GetParam(aString(CONST_UNIT_ID), aStart(CONST_UNIT_ID), aEof(CONST_UNIT_ID))
      pData(CONST_UNIT_CODE) = GetParam(aString(CONST_UNIT_CODE), aStart(CONST_UNIT_CODE), aEof(CONST_UNIT_CODE))
      pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
      pData(CONST_UNIT_NAME) = GetParam(aString(CONST_UNIT_NAME), aStart(CONST_UNIT_NAME), aEof(CONST_UNIT_NAME))
      pData(CONST_PART_SIZE) = GetParam(aString(CONST_PART_SIZE), aStart(CONST_PART_SIZE), aEof(CONST_PART_SIZE))
      pData(CONST_PART_MODEL) = GetParam(aString(CONST_PART_MODEL), aStart(CONST_PART_MODEL), aEof(CONST_PART_MODEL))
      pData(CONST_REMARK) = GetParam(aString(CONST_REMARK), aStart(CONST_REMARK), aEof(CONST_REMARK))
      pData(CONST_PETROL_GRADE_ID) = GetParam(aString(CONST_PETROL_GRADE_ID), aStart(CONST_PETROL_GRADE_ID), aEof(CONST_PETROL_GRADE_ID))
      pData(CONST_MAP_QTY) = Format_Number(GetParam(aString(CONST_MAP_QTY), aStart(CONST_MAP_QTY), aEof(CONST_MAP_QTY)), 1, True)
      
      pData(CONST_CREATE_USER) = GetParam(aString(CONST_CREATE_USER), aStart(CONST_CREATE_USER), aEof(CONST_CREATE_USER))
      pData(CONST_CREATE_DATETIME) = ThaiDate(GetParam(aString(CONST_CREATE_DATETIME), aStart(CONST_CREATE_DATETIME), aEof(CONST_CREATE_DATETIME)))
      pData(CONST_UPDATE_USER) = GetParam(aString(CONST_UPDATE_USER), aStart(CONST_UPDATE_USER), aEof(CONST_UPDATE_USER))
      pData(CONST_UPDATE_DATETIME) = ThaiDate(GetParam(aString(CONST_UPDATE_DATETIME), aStart(CONST_UPDATE_DATETIME), aEof(CONST_UPDATE_DATETIME)))

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i

   mCGridEx.Rebind
   
   ListPetrolMap = True
   
   mMode = Ready
   
   Call SetMode(Me, mMode)
   Call SetLocalMode

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "ListPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrolMap() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim RowCount As Long

   UpdatePetrolMap = False
   
   strServiceName = "E3_UpdPetrolMap"
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "PART_ID", mCArray.data(grdData.row, CONST_PART_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If txtMapQTY.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, "จำนวนตามหน่วยนับของชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION)
'      txtMapQTY.SetFocus
      GoTo BEFORE_EXIT
   ElseIf CDbl(txtMapQTY.Text) = 0 Then
      Call MsgBox(GetMsg(Invalid_Data, "จำนวนตามหน่วยนับของชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION)
'      txtMapQTY.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "MAP_QTY", Format_Number(Trim$(txtMapQTY.Text), 2, False)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not CallService(gSASc, strServiceName, pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdatePetrolMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolMap")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolMap", gErrhandler.LastErrMsg
End Function

Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next obj
   
   mCArray.Clear
   mCGridEx.Rebind
   
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle

   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtPartTypeCode.Text = ""
   txtPartTypeName.Text = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtUnitShortName2.Text = ""
   txtMapQTY.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDatetime.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDatetime.Text = ""
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub
