VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS366 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS366.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "Dummy2"
      Height          =   300
      Left            =   8310
      TabIndex        =   91
      Top             =   6690
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "Dummy1"
      Height          =   300
      Left            =   7500
      TabIndex        =   90
      Top             =   6690
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ส่งคลังพัสดุ"
      Height          =   300
      Left            =   5820
      TabIndex        =   82
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   60
      TabIndex        =   7
      Top             =   0
      Width           =   11640
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   240
         TabIndex        =   9
         Top             =   1590
         Width           =   5685
         _ExtentX        =   10028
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
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9635
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1845
         _ExtentX        =   3254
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6450
         TabIndex        =   11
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3450
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1845
         _ExtentX        =   3254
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   720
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
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   1305
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   300
            Index           =   1
            Left            =   8670
            Style           =   1  'Graphical
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6030
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3045
            Style           =   1  'Graphical
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1440
            TabIndex        =   25
            Top             =   120
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtFromSection 
            Height          =   315
            Left            =   1440
            TabIndex        =   26
            Top             =   480
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1440
            TabIndex        =   27
            Top             =   840
            Width           =   9780
            _ExtentX        =   17251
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4860
            TabIndex        =   30
            Top             =   120
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7500
            TabIndex        =   32
            Top             =   120
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtToSection 
            Height          =   315
            Left            =   4860
            TabIndex        =   33
            Top             =   480
            Width           =   2505
            _ExtentX        =   4419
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
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   660
            TabIndex        =   24
            Top             =   870
            Width           =   675
         End
         Begin VB.Label lblToSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4575
            TabIndex        =   23
            Top             =   510
            Width           =   180
         End
         Begin VB.Label lblFromSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            Height          =   195
            Left            =   1065
            TabIndex        =   22
            Top             =   510
            Width           =   270
         End
         Begin VB.Label lblRecDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับคืน"
            Height          =   195
            Left            =   6660
            TabIndex        =   21
            Top             =   150
            Width           =   735
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4065
            TabIndex        =   20
            Top             =   150
            Width           =   690
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   450
            TabIndex        =   19
            Top             =   150
            Width           =   885
         End
      End
      Begin VB.Frame fra1 
         BackColor       =   &H00E8EFE0&
         Height          =   4035
         Left            =   180
         TabIndex        =   14
         Top             =   1980
         Width           =   11300
         Begin GridEX20.GridEX grdData 
            Height          =   1485
            Left            =   120
            TabIndex        =   34
            Top             =   120
            Width           =   10990
            _ExtentX        =   19394
            _ExtentY        =   2619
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
            Column(1)       =   "frmEMSS366.frx":0005
            Column(2)       =   "frmEMSS366.frx":00CD
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS366.frx":0171
            FormatStyle(2)  =   "frmEMSS366.frx":0251
            FormatStyle(3)  =   "frmEMSS366.frx":03AD
            FormatStyle(4)  =   "frmEMSS366.frx":045D
            FormatStyle(5)  =   "frmEMSS366.frx":0511
            FormatStyle(6)  =   "frmEMSS366.frx":05E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS366.frx":06A1
         End
         Begin VB.Frame fraPetrolGrade 
            BackColor       =   &H00E8EFE0&
            Height          =   975
            Left            =   120
            TabIndex        =   54
            Top             =   1590
            Width           =   10990
            Begin EMS.SmartTextBox txtPetrolGradeCode 
               Height          =   315
               Left            =   1290
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   210
               Width           =   1845
               _ExtentX        =   3254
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
            Begin EMS.SmartTextBox txtGradeUnitName 
               Height          =   315
               Left            =   6720
               TabIndex        =   58
               TabStop         =   0   'False
               Top             =   600
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtGradeUnitPrice 
               Height          =   315
               Left            =   1290
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   570
               Width           =   1215
               _ExtentX        =   2143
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
               Left            =   3180
               TabIndex        =   61
               TabStop         =   0   'False
               Top             =   210
               Width           =   4755
               _ExtentX        =   8387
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
            Begin EMS.SmartTextBox txtGradeRetQTY 
               Height          =   315
               Left            =   3780
               TabIndex        =   62
               TabStop         =   0   'False
               Top             =   570
               Width           =   1425
               _ExtentX        =   2514
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   8
               MaxValue        =   9999999999.9
               MaxLength       =   15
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
               Left            =   8850
               TabIndex        =   92
               TabStop         =   0   'False
               Top             =   210
               Width           =   1845
               _ExtentX        =   3254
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
            Begin VB.Label lblGroup 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กลุ่มน้ำมัน"
               Height          =   195
               Left            =   8055
               TabIndex        =   93
               Top             =   270
               Width           =   720
            End
            Begin VB.Label lblGradeRetQTY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดคงเหลือ"
               Height          =   195
               Left            =   2865
               TabIndex        =   63
               Top             =   600
               Width           =   840
            End
            Begin VB.Label lblGradeUnitPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อหน่วย"
               Height          =   195
               Left            =   225
               TabIndex        =   60
               Top             =   600
               Width           =   960
            End
            Begin VB.Label lblGradeUnitName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               Height          =   195
               Left            =   5970
               TabIndex        =   57
               Top             =   600
               Width           =   645
            End
            Begin VB.Label lblPetrolGrade 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสชนิดน้ำมัน"
               Height          =   195
               Left            =   150
               TabIndex        =   55
               Top             =   240
               Width           =   1035
            End
         End
         Begin VB.Frame fraPart 
            BackColor       =   &H00E8EFE0&
            Height          =   1455
            Left            =   120
            TabIndex        =   35
            Top             =   2520
            Width           =   10990
            Begin VB.CommandButton cmdPart 
               Caption         =   "..."
               Height          =   300
               Left            =   2520
               Style           =   1  'Graphical
               TabIndex        =   39
               TabStop         =   0   'False
               Top             =   600
               Width           =   315
            End
            Begin VB.CommandButton cmdAddItem 
               Caption         =   "เพิ่มรายการ"
               Height          =   300
               Left            =   9540
               TabIndex        =   38
               Top             =   240
               Width           =   1245
            End
            Begin VB.CommandButton cmdEditItem 
               Caption         =   "แก้ไขรายการ"
               Height          =   300
               Left            =   9540
               TabIndex        =   37
               Top             =   600
               Width           =   1245
            End
            Begin VB.CommandButton cmdDeleteItem 
               Caption         =   "ลบรายการ"
               Height          =   300
               Left            =   9540
               TabIndex        =   36
               Top             =   960
               Width           =   1245
            End
            Begin EMS.SmartTextBox txtMakeCode 
               Height          =   315
               Left            =   1290
               TabIndex        =   40
               TabStop         =   0   'False
               Top             =   240
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtPartCode 
               Height          =   315
               Left            =   1290
               TabIndex        =   41
               Top             =   600
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtReturnUnitName 
               Height          =   315
               Left            =   6930
               TabIndex        =   42
               TabStop         =   0   'False
               Top             =   240
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtReturnPrice 
               Height          =   315
               Left            =   1290
               TabIndex        =   43
               Top             =   960
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtReturnQuantity 
               Height          =   315
               Left            =   3570
               TabIndex        =   44
               Top             =   960
               Width           =   855
               _ExtentX        =   1508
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
            Begin EMS.SmartTextBox txtMakeName 
               Height          =   315
               Left            =   2550
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   240
               Width           =   3135
               _ExtentX        =   5530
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
            Begin EMS.SmartTextBox txtPartName 
               Height          =   315
               Left            =   2880
               TabIndex        =   46
               TabStop         =   0   'False
               Top             =   600
               Width           =   3135
               _ExtentX        =   5530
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
            Begin EMS.SmartTextBox txtReturnTotalPrice 
               Height          =   315
               Left            =   5370
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   960
               Width           =   1455
               _ExtentX        =   2566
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
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtFillIn 
               Height          =   315
               Left            =   6930
               TabIndex        =   83
               Top             =   600
               Width           =   1215
               _ExtentX        =   2143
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
            Begin VB.Label lblMapping 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   6990
               TabIndex        =   89
               Top             =   990
               Width           =   45
            End
            Begin VB.Label lblFillIn 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บรรจุใน"
               Height          =   195
               Left            =   6240
               TabIndex        =   84
               Top             =   630
               Width           =   585
            End
            Begin VB.Label lblReturnToltalPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ราคารวม"
               Height          =   195
               Left            =   4635
               TabIndex        =   53
               Top             =   990
               Width           =   630
            End
            Begin VB.Label lblReturnMake 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสยี่ห้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   600
               TabIndex        =   51
               Top             =   240
               Width           =   585
            End
            Begin VB.Label lbReturnlPart 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   225
               TabIndex        =   50
               Top             =   600
               Width           =   960
            End
            Begin VB.Label lblReturnUnitName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               Height          =   195
               Left            =   6180
               TabIndex        =   49
               Top             =   270
               Width           =   645
            End
            Begin VB.Label lblReturnPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อหน่วย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   225
               TabIndex        =   48
               Top             =   990
               Width           =   960
            End
            Begin VB.Label lblReturnQuantity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่คืน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   2640
               TabIndex        =   47
               Top             =   990
               Width           =   825
            End
         End
      End
      Begin VB.Frame fra2 
         BackColor       =   &H00E8EFE0&
         Height          =   4035
         Left            =   180
         TabIndex        =   65
         Top             =   1980
         Width           =   11300
         Begin VB.Frame fraReceiver 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้รับ"
            Height          =   1455
            Left            =   5640
            TabIndex        =   73
            Top             =   1560
            Width           =   5295
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   4890
               Style           =   1  'Graphical
               TabIndex        =   74
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtReceivePosition 
               Height          =   315
               Left            =   870
               TabIndex        =   75
               Top             =   810
               Width           =   2775
               _ExtentX        =   4895
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   4
               Left            =   3600
               TabIndex        =   76
               Top             =   367
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReceiveName 
               Height          =   315
               Left            =   150
               TabIndex        =   87
               Top             =   330
               Width           =   2700
               _ExtentX        =   4763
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
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Index           =   1
               Left            =   3045
               TabIndex        =   78
               Top             =   390
               Width           =   480
            End
            Begin VB.Label lblReceivePosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   210
               TabIndex        =   77
               Top             =   840
               Width           =   600
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   8910
            Style           =   1  'Graphical
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   600
            Width           =   315
         End
         Begin VB.Frame fraSender 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้จัดส่ง"
            ForeColor       =   &H00FF0000&
            Height          =   1455
            Left            =   360
            TabIndex        =   66
            Top             =   1560
            Width           =   5175
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   4770
               Style           =   1  'Graphical
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtSendPosition 
               Height          =   315
               Left            =   840
               TabIndex        =   68
               Top             =   810
               Width           =   2655
               _ExtentX        =   4683
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   3
               Left            =   3480
               TabIndex        =   69
               Top             =   367
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboSendName 
               Height          =   315
               Left            =   120
               TabIndex        =   86
               Top             =   330
               Width           =   2700
               _ExtentX        =   4763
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
            Begin VB.Label lblSendPosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   180
               TabIndex        =   71
               Top             =   840
               Width           =   600
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Index           =   2
               Left            =   2955
               TabIndex        =   70
               Top             =   390
               Width           =   480
            End
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   7620
            TabIndex        =   79
            Top             =   600
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSendBy 
            Height          =   315
            Left            =   1200
            TabIndex        =   80
            Top             =   600
            Width           =   5415
            _ExtentX        =   9551
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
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
         Begin VB.Label lblSendBy 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ส่งไปโดย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   64
            Top             =   600
            Width           =   645
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   7260
            TabIndex        =   81
            Top             =   630
            Width           =   315
         End
      End
      Begin VB.Label lblDocStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7920
         TabIndex        =   88
         Top             =   1650
         Width           =   555
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5640
         TabIndex        =   18
         Top             =   6120
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8490
         TabIndex        =   17
         Top             =   6120
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   0
         Left            =   2580
         TabIndex        =   16
         Top             =   6120
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   6120
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   2
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   3
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4680
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10590
      TabIndex        =   6
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9450
      TabIndex        =   5
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10590
      TabIndex        =   85
      Top             =   6600
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS366"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS366"
Private Const FORM_TITLE = "คืนน้ำมันเข้าคลังพัสดุ"
Private Const SCREEN_ID = "EMSS366"

Private Const CONST_COL_COUNT = 25

Private Const CONST_SEQUENCE = 0
Private Const CONST_RETURN_MAKE_CODE = 1
Private Const CONST_RETURN_MAKE_NAME = 2
Private Const CONST_RETURN_PART_CODE = 3
Private Const CONST_RETURN_PART_NAME = 4
Private Const CONST_RETURN_UNIT_NAME = 5
Private Const CONST_RETURN_QUANTITY = 6
Private Const CONST_RETURN_PRICE = 7
Private Const CONST_RETURN_TOTAL_PRICE = 8
Private Const CONST_FILL_IN = 9
Private Const CONST_PART_RETURN_D_ID = 10
Private Const CONST_RETURN_PART_ID = 11
Private Const CONST_RETURN_UNIT_ID = 12
Private Const CONST_RETURN_MAKE_ID = 13
Private Const CONST_PETROL_RET_MAP_ID = 14
Private Const CONST_PETROL_TRANS_REC_ID = 15
Private Const CONST_PETROL_GRADE_ID = 16
Private Const CONST_PETROL_GRADE_GROUP = 17
Private Const CONST_PETROL_GRADE_CODE = 18
Private Const CONST_PETROL_GRADE_DESC = 19
Private Const CONST_GRADE_UNIT_ID = 20
Private Const CONST_GRADE_UNIT_NAME = 21
Private Const CONST_GRADE_UNIT_PRICE = 22
Private Const CONST_GRADE_RET_QTY = 23
Private Const CONST_MAP_QTY = 24

Private Const CONST_P_PETROL_GRADE_GROUP = 0
Private Const CONST_P_PETROL_GRADE_CODE = 1
Private Const CONST_P_PETROL_GRADE_DESC = 2
Private Const CONST_P_REC_TRANS_DATETIME = 3
Private Const CONST_P_REF_DOC_RECEIVE = 4
Private Const CONST_P_UNIT_SHORT_NAME = 5
Private Const CONST_P_UNIT_PRICE = 6
Private Const CONST_P_REC_QUANTITY = 7
Private Const CONST_P_PETROL_TRANS_REC_ID = 8
Private Const CONST_P_PETROL_GRADE_ID = 9
Private Const CONST_P_UNIT_ID = 10
Private Const CONST_P_PETROL_REQ_ID = 11
Private Const CONST_P_RETURN_PART_ID = 12
Private Const CONST_P_RETURN_PART_CODE = 13
Private Const CONST_P_RETURN_PART_NAME = 14
Private Const CONST_P_RETURN_MAKE_ID = 15
Private Const CONST_P_RETURN_MAKE_CODE = 16
Private Const CONST_P_RETURN_MAKE_NAME = 17
Private Const CONST_P_RETURN_UNIT_ID = 18
Private Const CONST_P_RETURN_UNIT_NAME = 19
Private Const CONST_P_RETURN_UNIT_PRICE = 20
Private Const CONST_P_RETURN_QUANTITY = 21
Private Const CONST_P_MAP_QTY = 22

Private Const CONST_M_PART_CODE = 0
Private Const CONST_M_PART_NAME = 1
Private Const CONST_M_PART_TYPE_NAME = 2
Private Const CONST_M_UNIT_SHORT_NAME = 3
Private Const CONST_M_MAKE_CODE = 4
Private Const CONST_M_MAKE_NAME = 5
Private Const CONST_M_PART_MODEL = 6
Private Const CONST_M_MAP_QTY = 7
Private Const CONST_M_COMPARE_UNIT_DESC = 8
Private Const CONST_M_PART_ID = 9
Private Const CONST_M_PART_TYPE_CODE = 10
Private Const CONST_M_UNIT_CODE = 11
Private Const CONST_M_PETROL_GRADE_ID = 12
Private Const CONST_M_MAKE_ID = 13

Private Const CONST_RETURN_DOC_STATUS_O = "O"   'จัดทำเอกสาร
Private Const CONST_RETURN_DOC_STATUS_S = "S"   'ส่งคลังพัสดุ
Private Const CONST_RETURN_DOC_STATUS_C = "C"   'รับแล้ว

Private Const CONST_SERVICE_OPTION_E = "E"   'Update normal
Private Const CONST_SERVICE_OPTION_S = "S"   'Update ส่งคลังพัสดุ
Private Const CONST_SERVICE_OPTION_C = "C"   'Update ยกเลิกส่งคลัง

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mScrMode As Enum_ScrMode

Private mPartReturnID As String
Private mPetrolControlID As String
Private mPetrolGradeID As String
Private mMakeID As String
Private mPartID As String
Private mDocNO As String
Private mDocSTATUS As String
Private mServiceOption As String
Private mFlagShowDetail As Boolean
Private mFlagProcessByUser As Boolean
Private mFlagMakeCodeOK As Boolean
Private mFlagPartCodeOK As Boolean
Private mMapQTY As String
Private mYearMonth As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let PetrolControlID(id As String)
   mPetrolControlID = id
End Property

Public Property Let DocNo(DOC_NO As String)
   mDocNO = DOC_NO
End Property

Public Property Let ShowDetail(flag As Boolean)
   mFlagShowDetail = flag
End Property

Public Property Let InitScreenMode(sMode As Enum_ScrMode)
   mScrMode = sMode
End Property

Public Property Let YearMonth(value As String)
   mYearMonth = value
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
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
    
    Me.tag = SCREEN_ID & "-" & gCurrBudgetType
    cmdAdd.tag = "ADD"
    cmdEdit.tag = "EDIT"
    cmdDelete.tag = "DELETE"
    cmdSearch.tag = "SEARCH"
    cmdDocNo.tag = "SEARCH"
    cmdPrint.tag = "PRINT"
    cmdApprove.tag = "APPROVE"
    cmdCancelApprove.tag = "CANCEL_APPROVE"
    
    Call InitForm_Style(Me)
    
   Call InitGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty
   
   If mScrMode = Add Then
      mMainMode = Add
      mSubMode = Ready
   ElseIf Not mFlagShowDetail Then
      mMainMode = Initial
      mSubMode = Initial
   Else
      mMainMode = Ready
      mSubMode = Initial
   End If
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS366 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MySearchClick
   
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

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS851
   Dim cls As clsMake
   Set frm = New frmEMSS851
   
   frm.show vbModal
   
   If Not frm.gConfirm Then
      GoTo BEFORE_EXIT
   End If
   
   Set cls = frm.gClsMake
   mMakeID = cls.MakeID
   txtMakeCode.Text = cls.MakeCode
   txtMakeName.Text = cls.MakeName
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS374
   
   Set frm = New frmEMSS374
   frm.PetrolGradeID = mCArray(grdData.row, CONST_PETROL_GRADE_ID)
   Load frm
   frm.show vbModal, Me
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True
   
   txtPartCode.Text = frm.DataM(CONST_M_PART_CODE)
   mPartID = frm.DataM(CONST_M_PART_ID)
   txtPartName.Text = frm.DataM(CONST_M_PART_NAME)
   txtMakeCode.Text = frm.DataM(CONST_M_MAKE_CODE)
   mMakeID = frm.DataM(CONST_M_MAKE_ID)
   txtMakeName.Text = frm.DataM(CONST_M_MAKE_NAME)
   txtReturnUnitName.Text = frm.DataM(CONST_M_UNIT_SHORT_NAME)
   txtReturnPrice.Text = ""
   txtReturnQuantity.Text = ""
   mMapQTY = frm.DataM(CONST_M_MAP_QTY)
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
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
   
   Call ClearMainData
   
   mMainMode = Add
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mMainMode = edit
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " เอกสารคืนน้ำมันเข้าคลังพัสดุ "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeletePetrolReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MySearchClick
   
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Dim ErrCode As Long
   Dim clsReport As clsReport
   
   Set clsReport = New clsRptEMSF308
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mPartReturnID, "PART_RETURN_ID")

   If Not clsReport.Prints(ErrCode) Then GoTo BEFORE_EXIT
   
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

Private Sub cmdUpdateDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mDocSTATUS = CONST_RETURN_DOC_STATUS_O Then
      If MsgBox(GetMsg(Confirmation, "ส่งคลังพัสดุ "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   
      If Not ApprovePetrolReturn Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mDocSTATUS = CONST_RETURN_DOC_STATUS_S Then
      If MsgBox(GetMsg(Confirmation, "ยกเลิกส่งคลัง "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
      
      If Not CancelPetrolReturn Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetPetrolReturn Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateDoc_Click")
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
   
   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode = Add Then
      If Not InsertPetrolReturn Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mMainMode = edit Then
      If Not UpdatePetrolReturn Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetPetrolReturn Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mMainMode = Add Then
      Call ClearMainData
      mMainMode = Initial
      mSubMode = Initial
   ElseIf mMainMode = edit Then
      If Not GetPetrolReturn Then
         GoTo BEFORE_EXIT
      End If
      mMainMode = Ready
      mSubMode = Initial
   End If
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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
   
   Me.Hide
   Call frmEMSS352.RefreshGrid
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

Private Sub cmdAddItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS367
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Integer
   
   Set frm = New frmEMSS367
   
   frm.PetrolControlID = mPetrolControlID
   frm.show vbModal
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearSubData
   
   pData(CONST_SEQUENCE) = str(mCArray.ItemCount + 1)
   pData(CONST_RETURN_MAKE_CODE) = frm.GrdArray(1, CONST_P_RETURN_MAKE_CODE)
   pData(CONST_RETURN_MAKE_NAME) = frm.GrdArray(1, CONST_P_RETURN_MAKE_NAME)
   pData(CONST_RETURN_PART_CODE) = frm.GrdArray(1, CONST_P_RETURN_PART_CODE)
   pData(CONST_RETURN_PART_NAME) = frm.GrdArray(1, CONST_P_RETURN_PART_NAME)
   pData(CONST_RETURN_UNIT_NAME) = frm.GrdArray(1, CONST_P_RETURN_UNIT_NAME)
   pData(CONST_RETURN_QUANTITY) = Format_Number(frm.GrdArray(1, CONST_P_RETURN_QUANTITY), 0)
   pData(CONST_RETURN_PRICE) = Format_Number(frm.GrdArray(1, CONST_P_RETURN_UNIT_PRICE))
   pData(CONST_RETURN_TOTAL_PRICE) = Format_Number(str(CDbl(Format_Number(frm.GrdArray(1, CONST_P_RETURN_UNIT_PRICE), 2, False)) * CDbl(Format_Number(frm.GrdArray(1, CONST_P_RETURN_QUANTITY), 0, False))))
   pData(CONST_FILL_IN) = ""
   pData(CONST_PART_RETURN_D_ID) = ""
   pData(CONST_RETURN_PART_ID) = frm.GrdArray(1, CONST_P_RETURN_PART_ID)
   pData(CONST_RETURN_UNIT_ID) = frm.GrdArray(1, CONST_P_RETURN_UNIT_ID)
   pData(CONST_RETURN_MAKE_ID) = frm.GrdArray(1, CONST_P_RETURN_MAKE_ID)
   pData(CONST_PETROL_RET_MAP_ID) = ""
   pData(CONST_PETROL_TRANS_REC_ID) = frm.GrdArray(1, CONST_P_PETROL_TRANS_REC_ID)
   pData(CONST_PETROL_GRADE_ID) = frm.GrdArray(1, CONST_P_PETROL_GRADE_ID)
   pData(CONST_PETROL_GRADE_GROUP) = frm.GrdArray(1, CONST_P_PETROL_GRADE_GROUP)
   pData(CONST_PETROL_GRADE_CODE) = frm.GrdArray(1, CONST_P_PETROL_GRADE_CODE)
   pData(CONST_PETROL_GRADE_DESC) = frm.GrdArray(1, CONST_P_PETROL_GRADE_DESC)
   pData(CONST_GRADE_UNIT_ID) = frm.GrdArray(1, CONST_P_UNIT_ID)
   pData(CONST_GRADE_UNIT_NAME) = frm.GrdArray(1, CONST_P_UNIT_SHORT_NAME)
   pData(CONST_GRADE_UNIT_PRICE) = Format_Number(frm.GrdArray(1, CONST_P_UNIT_PRICE))
   pData(CONST_GRADE_RET_QTY) = Format_Number(frm.GrdArray(1, CONST_P_REC_QUANTITY))
   pData(CONST_MAP_QTY) = frm.GrdArray(1, CONST_P_MAP_QTY)
   
   
   If Not GetPartInvtory(pData(CONST_RETURN_PART_ID), pData(CONST_RETURN_PART_CODE)) Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Add (pData)
   mCGridEx.Rebind
   
   grdData.row = mCArray.ItemCount
   
   Call SetLocalMode

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   i = grdData.row
   If i <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPartInvtory(mPartID, txtPartCode.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray(i, CONST_RETURN_MAKE_ID) = mMakeID
   mCArray(i, CONST_RETURN_MAKE_CODE) = txtMakeCode.Text
   mCArray(i, CONST_RETURN_MAKE_NAME) = txtMakeName.Text
   mCArray(i, CONST_RETURN_PART_ID) = mPartID
   mCArray(i, CONST_RETURN_PART_CODE) = txtPartCode.Text
   mCArray(i, CONST_RETURN_PART_NAME) = txtPartName.Text
   mCArray(i, CONST_RETURN_PRICE) = txtReturnPrice.Text
   mCArray(i, CONST_RETURN_QUANTITY) = txtReturnQuantity.Text
   mCArray(i, CONST_RETURN_TOTAL_PRICE) = txtReturnTotalPrice.Text
   mCArray(i, CONST_FILL_IN) = Trim$(txtFillIn.Text)
   mCArray(i, CONST_MAP_QTY) = mMapQTY
   
   mCGridEx.RefreshRowIndex (i)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Integer
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการคืนน้ำมัน "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.data(i, CONST_SEQUENCE) = i
      Next i
   End If
   
   mCGridEx.Rebind
   
   mSubMode = Ready
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
   Me.Enabled = True
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If
   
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   i = grdData.row
   If i <= 0 Then
      GoTo BEFORE_EXIT
   End If
      
   mPetrolGradeID = mCArray(i, CONST_PETROL_GRADE_ID)
   txtGroup.Text = mCArray(i, CONST_PETROL_GRADE_GROUP)
   txtPetrolGradeCode.Text = mCArray(i, CONST_PETROL_GRADE_CODE)
   txtPetrolGradeDesc.Text = mCArray(i, CONST_PETROL_GRADE_DESC)
   txtGradeUnitName.Text = mCArray(i, CONST_GRADE_UNIT_NAME)
   txtGradeUnitPrice.Text = mCArray(i, CONST_GRADE_UNIT_PRICE)
   txtGradeRetQTY.Text = mCArray(i, CONST_GRADE_RET_QTY)
   
   txtMakeCode.Text = mCArray(i, CONST_RETURN_MAKE_CODE)
   mMakeID = mCArray(i, CONST_RETURN_MAKE_ID)
   txtMakeName.Text = mCArray(i, CONST_RETURN_MAKE_NAME)
   txtPartCode.Text = mCArray(i, CONST_RETURN_PART_CODE)
   mPartID = mCArray(i, CONST_RETURN_PART_ID)
   txtPartName.Text = mCArray(i, CONST_RETURN_PART_NAME)
   txtReturnUnitName.Text = mCArray(i, CONST_RETURN_UNIT_NAME)
   txtFillIn.Text = mCArray(i, CONST_FILL_IN)
   mMapQTY = mCArray(i, CONST_MAP_QTY)
   txtReturnPrice.Text = mCArray(i, CONST_RETURN_PRICE)
   txtReturnQuantity.Text = mCArray(i, CONST_RETURN_QUANTITY)
   txtReturnTotalPrice.Text = mCArray(i, CONST_RETURN_TOTAL_PRICE)
   
   Call CalculatePrice
   Call CalculateMapping
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle
    
    Select Case index
        Case 0
            fra1.Visible = True
            fra2.Visible = False
        Case 1
            fra1.Visible = False
            fra2.Visible = True
    End Select
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData("DOC_NO")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Or (mMainMode <> Initial And mMainMode <> Ready) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNO = Trim$(txtDocNo.Text)
   If Not GetPetrolReturn Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub txtReturnPrice_Change()
On Error GoTo ErrHandle
   
   If Len(Trim$(txtReturnPrice.Text)) = 0 Or Len(Trim$(txtReturnQuantity.Text)) = 0 Then
      txtReturnTotalPrice.Text = "0.00"
      GoTo BEFORE_EXIT
   End If
   
   txtReturnTotalPrice.Text = Format_Number(CDbl(Format_Number(txtReturnPrice.Text, 2, False)) * CDbl(Format_Number(txtReturnQuantity.Text, 0, False)))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReturnPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReturnQuantity_Change()
On Error GoTo ErrHandle
   
   Call CalculatePrice
   Call CalculateMapping
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReturnQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtmakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMakeCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMake Then
      GoTo BEFORE_EXIT
   End If
   
   mFlagMakeCodeOK = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtmakeCode_Change()
On Error GoTo ErrHandle

   If Not mFlagProcessByUser Or Not mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = ""
   mMakeID = ""
   txtMakeName.Text = ""
   txtPartCode.Text = ""
   mPartID = ""
   txtPartName.Text = ""
   txtReturnUnitName.Text = ""
   
   mFlagMakeCodeOK = False
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   err.Raise gErrhandler.LastErrNo, "txtMakeCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtPartCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If

'   If KeyAscii <> vbKeyReturn Or mFlagPartCodeOK Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Len(Trim$(mMakeID)) = 0 Then
'      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.enabled = True
'      If txtMakeCode.enabled Then
'         txtMakeCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   ElseIf Len(Trim$(txtPartCode.Text)) = 0 Then
'      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.enabled = True
'      If txtPartCode.enabled Then
'         txtPartCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not GetPart Then
'      GoTo BEFORE_EXIT
'   End If
'
'   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle

   If Not mFlagProcessByUser Or Not mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = ""
   mMakeID = ""
   txtMakeName.Text = ""
   txtPartCode.Text = ""
   mPartID = ""
   txtPartName.Text = ""
   txtReturnUnitName.Text = ""
   
   txtReturnPrice.Text = ""
   txtReturnQuantity.Text = ""
   txtReturnTotalPrice.Text = ""
   
   mFlagMakeCodeOK = False
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   err.Raise gErrhandler.LastErrNo, "txtPartCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboSendName_Change()
   txtSendPosition.Text = cboSendName.Text2
End Sub

Private Sub cboSendName_Click()
   txtSendPosition.Text = cboSendName.Text2
End Sub

Private Sub cboReceiveName_Change()
   txtReceivePosition.Text = cboReceiveName.Text2
End Sub

Private Sub cboReceiveName_Click()
   txtReceivePosition.Text = cboReceiveName.Text2
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub MySearchClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS368
   Set frm = New frmEMSS368
   
   frm.show vbModal
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = frm.DocNo
   mDocNO = Trim$(txtDocNo.Text)
   
   If Not GetPetrolReturn Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   txtDocNo.TabIndex = index
   index = index + 1
   cmdDocNo.TabIndex = index
   index = index + 1
   mskDate(0).TabIndex = index
   index = index + 1
   cmdDate(0).TabIndex = index
   index = index + 1
   mskDate(1).TabIndex = index
   index = index + 1
   cmdDate(1).TabIndex = index
   index = index + 1
   txtFromSection.TabIndex = index
   index = index + 1
   txtToSection.TabIndex = index
   index = index + 1
   txtRemark.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   txtMakeCode.TabIndex = index
   index = index + 1
   txtPartCode.TabIndex = index
   index = index + 1
   txtFillIn.TabIndex = index
   index = index + 1
   txtReturnPrice.TabIndex = index
   index = index + 1
   txtReturnQuantity.TabIndex = index
   index = index + 1
   cmdAddItem.TabIndex = index
   index = index + 1
   cmdEditItem.TabIndex = index
   index = index + 1
   cmdDeleteItem.TabIndex = index
   index = index + 1
   txtSendBy.TabIndex = index
   index = index + 1
   mskDate(2).TabIndex = index
   index = index + 1
   cboSendName.TabIndex = index
   index = index + 1
   mskDate(3).TabIndex = index
   index = index + 1
   cmdDate(3).TabIndex = index
   index = index + 1
   txtSendPosition.TabIndex = index
   index = index + 1
   cboReceiveName.TabIndex = index
   index = index + 1
   mskDate(4).TabIndex = index
   index = index + 1
   cmdDate(4).TabIndex = index
   index = index + 1
   txtReceivePosition.TabIndex = index
   index = index + 1
   cmdAdd.TabIndex = index
   index = index + 1
   cmdEdit.TabIndex = index
   index = index + 1
   cmdDelete.TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdPrint.TabIndex = index
   index = index + 1
   cmdUpdateDoc.TabIndex = index
   index = index + 1
   cmdSave.TabIndex = index
   index = index + 1
   cmdCancel.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDocNo.MaxLength = 20
   txtFromSection.MaxLength = 100
   txtToSection.MaxLength = 100
   txtRemark.MaxLength = 250
   
   txtMakeCode.MaxLength = 5
   txtPartCode.MaxLength = 20
   txtFillIn.MaxLength = 50
   txtReturnPrice.MaxValue = 100000000000000#
   txtReturnPrice.alignment = vbRightJustify
   txtReturnPrice.InputStyle = eCurrency
   txtReturnQuantity.MaxValue = 999999
   txtReturnQuantity.alignment = vbRightJustify
   txtReturnQuantity.InputStyle = eNumberHasComma
   
   txtSendBy.MaxLength = 100
   txtSendPosition.MaxLength = 100
   txtReceivePosition.MaxLength = 100

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
    
   SmartTab1.AddMenu ("รายการคืนน้ำมัน")
   SmartTab1.AddMenu ("ข้อมูลการลงนาม")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   cboSendName.Clone = gCboOfficer
   cboReceiveName.Clone = gCboOfficer
   
   cboSendName.LockLevel = cbsOffice
   cboReceiveName.LockLevel = cbsOffice
   
   If mFlagShowDetail Then
      txtDocNo.Text = mDocNO
      If Not GetPetrolReturn Then
         GoTo BEFORE_EXIT
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่คืน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บรรจุใน", 2, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_RETURN_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_RET_MAP_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANS_REC_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_DESC", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GRADE_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GRADE_UNIT_NAME", 0, jgexAlignCenter, , , False)
   

   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Dim obj As control
   
   'MainMode
   Select Case mMainMode
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         cmdUpdateDoc.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
      
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         cmdUpdateDoc.Visible = True
         
         If mDocSTATUS = CONST_RETURN_DOC_STATUS_O Then
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            cmdUpdateDoc.Caption = "ส่งคลังพัสดุ"
            cmdUpdateDoc.Enabled = cBoolTag(cmdApprove.tag)
         ElseIf mDocSTATUS = CONST_RETURN_DOC_STATUS_S Then
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = False
            cmdUpdateDoc.Caption = "ยกเลิกส่งคลัง"
            cmdUpdateDoc.Enabled = cBoolTag(cmdCancelApprove.tag)
         Else
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdUpdateDoc.Caption = "ยกเลิกส่งคลัง"
            cmdUpdateDoc.Enabled = False
         End If
         
         cmdSave.Visible = False
         cmdCancel.Visible = False
         
      Case Add
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         txtFromSection.Enabled = True
         txtToSection.Enabled = True
         txtRemark.Enabled = True
         
         txtSendBy.Enabled = True
         mskDate(2).Enabled = True
         cmdDate(2).Enabled = True
         cboSendName.Enabled = True
         mskDate(3).Enabled = True
         cmdDate(3).Enabled = True
         txtSendPosition.Enabled = True
         cboReceiveName.Enabled = True
         mskDate(4).Enabled = True
         cmdDate(4).Enabled = True
         txtReceivePosition.Enabled = True
         
         cmdUpdateDoc.Visible = False
         
      Case edit
         If mDocSTATUS = CONST_RETURN_DOC_STATUS_O Then
            txtDocNo.Enabled = True
            cmdDocNo.Enabled = False
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            mskDate(1).Enabled = False
            mskDate(1).Enabled = False
            txtFromSection.Enabled = True
            txtToSection.Enabled = True
            txtRemark.Enabled = True
            
            txtSendBy.Enabled = True
            mskDate(2).Enabled = True
            cmdDate(2).Enabled = True
            cboSendName.Enabled = True
            mskDate(3).Enabled = True
            cmdDate(3).Enabled = True
            txtSendPosition.Enabled = True
            cboReceiveName.Enabled = True
            mskDate(4).Enabled = True
            cmdDate(4).Enabled = True
            txtReceivePosition.Enabled = True
         Else
            txtDocNo.Enabled = False
            cmdDocNo.Enabled = False
            mskDate(0).Enabled = False
            cmdDate(0).Enabled = False
            mskDate(1).Enabled = False
            mskDate(1).Enabled = False
            txtFromSection.Enabled = False
            txtToSection.Enabled = False
            txtRemark.Enabled = False
            
            txtSendBy.Enabled = True
            mskDate(2).Enabled = True
            cmdDate(2).Enabled = True
            cboSendName.Enabled = True
            mskDate(3).Enabled = True
            cmdDate(3).Enabled = True
            txtSendPosition.Enabled = True
            cboReceiveName.Enabled = True
            mskDate(4).Enabled = True
            cmdDate(4).Enabled = True
            txtReceivePosition.Enabled = True
         End If
         
         cmdUpdateDoc.Visible = False
         
   End Select
   
   'SubMode
   Select Case mSubMode
      Case Initial
         grdData.Enabled = True
      
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         
         txtPartCode.Enabled = False
         txtFillIn.Enabled = False
         txtReturnPrice.Enabled = False
         txtReturnQuantity.Enabled = False
         
      Case Ready
         grdData.Enabled = True
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = True
         cmdDeleteItem.Visible = True
         
         If mDocSTATUS = CONST_RETURN_DOC_STATUS_O Or mDocSTATUS = "" Then
            If mCArray.ItemCount > 0 Then
               txtPartCode.Enabled = True
               cmdPart.Enabled = True
               txtReturnPrice.Enabled = True
               txtReturnQuantity.Enabled = True
               txtFillIn.Enabled = True
            
               cmdAddItem.Enabled = True
               cmdEditItem.Enabled = True
               cmdDeleteItem.Enabled = True
            Else
               txtPartCode.Enabled = False
               cmdPart.Enabled = False
               txtReturnPrice.Enabled = False
               txtReturnQuantity.Enabled = False
               txtFillIn.Enabled = False
               
               cmdAddItem.Enabled = True
               cmdEditItem.Enabled = False
               cmdDeleteItem.Enabled = False
            End If
         ElseIf mDocSTATUS = CONST_RETURN_DOC_STATUS_S Or mDocSTATUS = CONST_RETURN_DOC_STATUS_C Then
            txtPartCode.Enabled = False
            cmdPart.Enabled = False
            txtReturnPrice.Enabled = False
            txtReturnQuantity.Enabled = False
            txtFillIn.Enabled = False
            
            cmdAddItem.Visible = False
            cmdEditItem.Visible = False
            cmdDeleteItem.Visible = False
         End If
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMainData(Optional clearOption As String = "")
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If clearOption = "" Then
            obj.Text = ""
         Else
            If clearOption = "DOC_NO" Then
               If obj.name <> "txtDocNo" Then
                  obj.Text = ""
               End If
            End If
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   mDocSTATUS = ""
   mMakeID = ""
   mPartID = ""
   
   lblDocStatus.Caption = "สถานะ -"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle

   mPetrolGradeID = ""
   txtPetrolGradeCode.Text = ""
   txtPetrolGradeDesc.Text = ""
   txtGradeUnitName.Text = ""
   txtGradeUnitPrice.Text = ""
   txtGradeRetQTY.Text = ""
   
   txtMakeCode.Text = ""
   mMakeID = ""
   txtMakeName.Text = ""
   txtPartCode.Text = ""
   mPartID = ""
   txtPartName.Text = ""
   txtReturnUnitName.Text = ""
   txtFillIn.Text = ""
   txtReturnPrice.Text = ""
   txtReturnQuantity.Text = ""
   txtReturnTotalPrice.Text = ""
   lblMapping.Caption = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim clsValidateOfficer As clsValidateCboOfficer
   Set clsValidateOfficer = New clsValidateCboOfficer
   
   ValidateMainData = False
   
  If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เอกสารเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่จัดทำ") Then
      GoTo BEFORE_EXIT
   End If
   
   If mYearMonth <> GetYearMonth(mskDate(0).Text) Then
'      MSgbox GetMsg(Invalid_Data,"วันที่จัดทำ"," วันที่จัดทำต้องอยู่ในเดือนปี"
   End If
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่รับคืน", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Missing_Data, "รายการคืนน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      If cmdAddItem.Enabled Then
         SmartTab1.Selected(0) = True
         cmdAddItem.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtSendBy.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ส่งไปโดย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtSendBy.Enabled Then
         SmartTab1.Selected(1) = True
         txtSendBy.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่ส่ง", True, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboSendName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อผู้จัดส่ง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboSendName.Enabled Then
         SmartTab1.Selected(1) = True
         cboSendName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtSendPosition.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้จัดส่ง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtSendPosition.Enabled Then
         SmartTab1.Selected(1) = True
         txtSendPosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(3), "วันที่ลงนามผู้จัดส่ง", True, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(3).Text <> gConstMskDate Then
      If DateCompare(mskDate(0).Text, mskDate(3).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ลงนามผู้จัดส่ง", " วันที่ลงนามผู้จัดส่งต้องไม่น้อยกว่าวันที่จัดทำ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(cboReceiveName.Text)) <> 0 Or Len(Trim$(txtReceivePosition.Text)) <> 0 Then
      If Len(Trim$(cboReceiveName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboReceiveName.Enabled Then
            SmartTab1.Selected(1) = True
            cboReceiveName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtReceivePosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtReceivePosition.Enabled Then
            SmartTab1.Selected(1) = True
            txtReceivePosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
    If Not ValidateMaskedDate(mskDate(4), "วันที่ลงนามผู้รับ", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(4).Text <> gConstMskDate Then
      If DateCompare(mskDate(0).Text, mskDate(4).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ลงนามผู้รับ", " วันที่ลงนามผู้รับต้องไม่น้อยกว่าวันที่จัดทำ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   'Validate Combo Officer
   Call clsValidateOfficer.AddCombo(cboSendName)
   Call clsValidateOfficer.AddCombo(cboReceiveName)
   If Not clsValidateOfficer.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData() As Boolean
On Error GoTo ErrHandle

   ValidateSubData = False
   
   If Len(Trim$(mPartID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         SmartTab1.Selected(0) = True
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtReturnPrice.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ราคาต่อหน่วย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnPrice.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Format_Number(txtReturnPrice.Text, 2, False)) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "ราคาต่อหน่วย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnPrice.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtReturnQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนที่คืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Format_Number(txtReturnQuantity.Text, 0, False)) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน", " จำนวนที่คืนต้องมากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(txtReturnQuantity.Text) * CDbl(mMapQTY) > CDbl(txtGradeRetQTY.Text) Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน", " จำนวนที่คืน " & lblMapping.Caption & " ซึ่งต้องไม่มากกว่ายอดคงเหลือ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateSubData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True, Optional ByVal smartTabIndex As Integer = -1) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name) Then
      Me.Enabled = True
      If smartTabIndex >= 0 Then SmartTab1.Selected(smartTabIndex) = True
      If obj.Enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolReturn() As Boolean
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
   
   GetPetrolReturn = False
   
   strServiceName = "E3_GetPetrolReturn"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mDocNO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mPartReturnID = SASDGetValue(gSASc, lngSout, "PART_RETURN_ID")
   txtDocNo.Text = SASDGetValue(gSASc, lngSout, "DOC_NO")
   If SASDGetValue(gSASc, lngSout, "DOC_DATE") <> "" Then
      mskDate(0).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   End If
   If SASDGetValue(gSASc, lngSout, "REC_DATE") <> "" Then
      mskDate(1).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "REC_DATE"))
   End If
   txtFromSection.Text = SASDGetValue(gSASc, lngSout, "FROM_SECTION")
   txtToSection.Text = SASDGetValue(gSASc, lngSout, "TO_SECTION")
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
   
   txtSendBy.Text = SASDGetValue(gSASc, lngSout, "SEND_BY")
   If SASDGetValue(gSASc, lngSout, "SEND_DATE") <> "" Then
      mskDate(2).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SEND_DATE"))
   End If
   cboSendName.TextStamp (SASDGetValue(gSASc, lngSout, "SEND_NAME"))
   If SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE") <> "" Then
      mskDate(3).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE"))
   End If
   txtSendPosition.Text = SASDGetValue(gSASc, lngSout, "SEND_POSITION")
   cboReceiveName.TextStamp (SASDGetValue(gSASc, lngSout, "RECEIVE_NAME"))
   If SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE") <> "" Then
      mskDate(4).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE"))
   End If
   txtReceivePosition.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "STATUS")
   lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(CONST_RETURN_MAKE_CODE, "RETURN_MAKE_CODE")
      Call .SetValue(CONST_RETURN_MAKE_NAME, "RETURN_MAKE_NAME")
      Call .SetValue(CONST_RETURN_PART_CODE, "RETURN_PART_CODE")
      Call .SetValue(CONST_RETURN_PART_NAME, "RETURN_PART_NAME")
      Call .SetValue(CONST_RETURN_UNIT_NAME, "RETURN_UNIT_NAME")
      Call .SetValue(CONST_RETURN_QUANTITY, "RETURN_QUANTITY")
      Call .SetValue(CONST_RETURN_PRICE, "RETURN_PRICE")
      Call .SetValue(CONST_RETURN_TOTAL_PRICE, "RETURN_TOTAL_PRICE")
      Call .SetValue(CONST_FILL_IN, "FILL_IN")
      Call .SetValue(CONST_PART_RETURN_D_ID, "PART_RETURN_D_ID")
      Call .SetValue(CONST_RETURN_PART_ID, "RETURN_PART_ID")
      Call .SetValue(CONST_RETURN_UNIT_ID, "RETURN_UNIT_ID")
      Call .SetValue(CONST_RETURN_MAKE_ID, "RETURN_MAKE_ID")
      Call .SetValue(CONST_PETROL_RET_MAP_ID, "PETROL_RET_MAP_ID")
      Call .SetValue(CONST_PETROL_TRANS_REC_ID, "PETROL_TRANS_REC_ID")
      Call .SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_PETROL_GRADE_GROUP, "GROUP_SHORT_NAME")
      Call .SetValue(CONST_PETROL_GRADE_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PETROL_GRADE_DESC, "PETROL_GRADE_DESC")
      Call .SetValue(CONST_GRADE_UNIT_ID, "GRADE_UNIT_ID")
      Call .SetValue(CONST_GRADE_UNIT_NAME, "GRADE_UNIT_NAME")
      Call .SetValue(CONST_GRADE_UNIT_PRICE, "GRADE_UNIT_PRICE")
      Call .SetValue(CONST_GRADE_RET_QTY, "GRADE_RET_QTY")
      Call .SetValue(CONST_MAP_QTY, "MAP_QTY")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_SEQUENCE) = str(i + 1)
         pData(CONST_RETURN_MAKE_CODE) = .GetValue(CONST_RETURN_MAKE_CODE)
         pData(CONST_RETURN_MAKE_NAME) = .GetValue(CONST_RETURN_MAKE_NAME)
         pData(CONST_RETURN_PART_CODE) = .GetValue(CONST_RETURN_PART_CODE)
         pData(CONST_RETURN_PART_NAME) = .GetValue(CONST_RETURN_PART_NAME)
         pData(CONST_RETURN_UNIT_NAME) = .GetValue(CONST_RETURN_UNIT_NAME)
         pData(CONST_RETURN_QUANTITY) = Format_Number(.GetValue(CONST_RETURN_QUANTITY), 0)
         pData(CONST_RETURN_PRICE) = Format_Number(.GetValue(CONST_RETURN_PRICE))
         pData(CONST_RETURN_TOTAL_PRICE) = Format_Number(.GetValue(CONST_RETURN_TOTAL_PRICE))
         pData(CONST_FILL_IN) = .GetValue(CONST_FILL_IN)
         pData(CONST_PART_RETURN_D_ID) = .GetValue(CONST_PART_RETURN_D_ID)
         pData(CONST_RETURN_PART_ID) = .GetValue(CONST_RETURN_PART_ID)
         pData(CONST_RETURN_UNIT_ID) = .GetValue(CONST_RETURN_UNIT_ID)
         pData(CONST_RETURN_MAKE_ID) = .GetValue(CONST_RETURN_MAKE_ID)
         pData(CONST_PETROL_RET_MAP_ID) = .GetValue(CONST_PETROL_RET_MAP_ID)
         pData(CONST_PETROL_TRANS_REC_ID) = .GetValue(CONST_PETROL_TRANS_REC_ID)
         pData(CONST_PETROL_GRADE_ID) = .GetValue(CONST_PETROL_GRADE_ID)
         pData(CONST_PETROL_GRADE_GROUP) = .GetValue(CONST_PETROL_GRADE_GROUP)
         pData(CONST_PETROL_GRADE_CODE) = .GetValue(CONST_PETROL_GRADE_CODE)
         pData(CONST_PETROL_GRADE_DESC) = .GetValue(CONST_PETROL_GRADE_DESC)
         pData(CONST_GRADE_UNIT_ID) = .GetValue(CONST_GRADE_UNIT_ID)
         pData(CONST_GRADE_UNIT_NAME) = .GetValue(CONST_GRADE_UNIT_NAME)
         pData(CONST_GRADE_UNIT_PRICE) = Format_Number(.GetValue(CONST_GRADE_UNIT_PRICE))
         pData(CONST_GRADE_RET_QTY) = Format_Number(.GetValue(CONST_GRADE_RET_QTY), 1, True)
         pData(CONST_MAP_QTY) = .GetValue(CONST_MAP_QTY)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
      
      mCGridEx.Rebind
   End With
   
   txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   GetPetrolReturn = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolReturn")
   err.Raise gErrhandler.LastErrNo, "GetPetrolReturn", gErrhandler.LastErrMsg
End Function

Private Function GetMake() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strServiceName As String
   
   GetMake = False
   
   strServiceName = "E6_GetMake"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", Trim$(txtMakeCode.Text)) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = SASDGetValue_Array(gSASc, lngSout, "MAKE_ID", 0)
   txtMakeName.Text = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", 0)
   
   GetMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function

Private Function GetPart() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strServiceName As String
   
   GetPart = False
   
   strServiceName = "E6_GetPart"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", Trim$(mMakeID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPartCode.Text) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = SASDGetValue_Array(gSASc, lngSout, "PART_ID", 0)
   txtPartName.Text = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", 0)
   txtReturnUnitName.Text = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", 0)
   
   GetPart = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart")
   err.Raise gErrhandler.LastErrNo, "GetPart", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   InsertPetrolReturn = False
   
   strServiceName = "E7_InsReturn"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_O) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_SECTION", Trim$(txtFromSection.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_SECTION", Trim$(txtToSection.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_BY", Trim$(txtSendBy.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_DATE", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_NAME", Trim$(cboSendName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_POSITION", Trim$(txtSendPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SIGN_SEND_DATE", DateDMY2YMD(Trim$(mskDate(3).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If mskDate(4).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "SIGN_RECEIVE_DATE", DateDMY2YMD(Trim$(mskDate(4).Text))) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", CONST_RETURN_DOC_STATUS_O) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If

   RowCount = 0
   For i = 1 To mCArray.ItemCount
      'Detail พัสดุ
      If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_RETURN_PART_ID), RowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_RETURN_QUANTITY), 0, False), RowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", Format_Number(mCArray(i, CONST_RETURN_PRICE), , False), RowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "FILL_IN", mCArray(i, CONST_FILL_IN), RowCount) Then GoTo BEFORE_EXIT
      'Detail น้ำมันหล่อลื่น
      If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_TRANS_REC_ID", mCArray(i, CONST_PETROL_TRANS_REC_ID), RowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_GRADE_ID", mCArray(i, CONST_PETROL_GRADE_ID), RowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "GRADE_UNIT_ID", mCArray(i, CONST_GRADE_UNIT_ID), RowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "GRADE_UNIT_PRICE", Format_Number(mCArray(i, CONST_GRADE_UNIT_PRICE), , False), RowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "GRADE_RET_QTY", Format_Number(CDbl(mCArray(i, CONST_RETURN_QUANTITY)) * CDbl(mCArray(i, CONST_MAP_QTY)), 2, False), RowCount) Then GoTo BEFORE_EXIT
      RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID_CNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
  mPartReturnID = SASDGetValue(gSASc, lngSout, "PART_RETURN_ID")
   mDocNO = Trim$(txtDocNo.Text)
   
   InsertPetrolReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolReturn")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolReturn", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrolReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   UpdatePetrolReturn = False
   
   strServiceName = "E7_UpdReturn"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   mServiceOption = CONST_SERVICE_OPTION_E
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_O) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_DATE", DateDMY2YMD(mskDate(2).Text)) Then
         GoTo BEFORE_EXIT:
      End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", mDocSTATUS) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mServiceOption = CONST_SERVICE_OPTION_E Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "FROM_SECTION", Trim$(txtFromSection.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "TO_SECTION", Trim$(txtToSection.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "SEND_BY", Trim$(txtSendBy.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "SEND_NAME", Trim$(cboSendName.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "SEND_POSITION", Trim$(txtSendPosition.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "SIGN_SEND_DATE", DateDMY2YMD(Trim$(mskDate(3).Text))) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePosition.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If mskDate(4).Text <> gConstMskDate Then
         If Not SASDAddVar(gSASc, lngSin, "SIGN_RECEIVE_DATE", DateDMY2YMD(Trim$(mskDate(4).Text))) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   
   
      RowCount = 0
      For i = 1 To mCArray.ItemCount
         'Detail พัสดุ
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_RETURN_PART_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_RETURN_QUANTITY), 0, False), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", Format_Number(mCArray(i, CONST_RETURN_PRICE), , False), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "FILL_IN", mCArray(i, CONST_FILL_IN), RowCount) Then GoTo BEFORE_EXIT
         'Detail น้ำมันหล่อลื่น
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_TRANS_REC_ID", mCArray(i, CONST_PETROL_TRANS_REC_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_GRADE_ID", mCArray(i, CONST_PETROL_GRADE_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "GRADE_UNIT_ID", mCArray(i, CONST_GRADE_UNIT_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "GRADE_UNIT_PRICE", Format_Number(mCArray(i, CONST_GRADE_UNIT_PRICE), , False), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "GRADE_RET_QTY", Format_Number(CDbl(mCArray(i, CONST_RETURN_QUANTITY)) * CDbl(mCArray(i, CONST_MAP_QTY)), 2, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      Next i
   
   Else
      RowCount = 0
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PART_CNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNO = Trim$(txtDocNo.Text)
   
   UpdatePetrolReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolReturn")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolReturn", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strServiceName As String
   
   DeletePetrolReturn = False
   
   strServiceName = "E7_DelReturn"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If

   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If


   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If

   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolReturn")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolReturn", gErrhandler.LastErrMsg
End Function

Private Function ApprovePetrolReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long

   ApprovePetrolReturn = False
   
   strServiceName = "E3_ApprovePetrolReturn"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   
   RowCount = 0
   For i = 1 To mCArray.ItemCount
      If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_RET_MAP_ID", mCArray(i, CONST_PETROL_RET_MAP_ID), RowCount) Then GoTo BEFORE_EXIT
      RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "RECORD_COUNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ApprovePetrolReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolReturn")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolReturn", gErrhandler.LastErrMsg
End Function

Private Function CancelPetrolReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   CancelPetrolReturn = False
   
   strServiceName = "E3_CancelPetrolReturn"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelPetrolReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelPetrolReturn")
   err.Raise gErrhandler.LastErrNo, "CancelPetrolReturn", gErrhandler.LastErrMsg
End Function

Private Function GetPartInvtory(ByVal PartID As String, ByVal PartCode As String) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim intCount As Integer

   GetPartInvtory = False
   
   strServiceName = "E3_GetPartInvtory"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PART_ID", PartID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   intCount = val(gSASc.SASDGetValue(lngSout, "CNT"))
   If intCount = 0 Then
         If MsgBox("หมายเลขพัสดุ " & PartCode & " ยังไม่ลงทะเบียน  ต้องการลงทะเบียนพัสดุหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         If Not InsertInventory(PartID) Then GoTo BEFORE_EXIT
   End If
   
   GetPartInvtory = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPartInvtory")
   err.Raise gErrhandler.LastErrNo, "GetPartInvtory", gErrhandler.LastErrMsg
End Function

Private Function InsertInventory(ByVal PartID As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   InsertInventory = False
   
   strServiceName = "E6_InsInventory"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID", PartID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "LAST_JOURNAL", DateDMY2YMD(CONST_INITIAL_DATE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BAL_FORWARD", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "TOT_STOCK", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertInventory = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertInventory")
   err.Raise gErrhandler.LastErrNo, "InsertInventory", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(docStatus As String) As String
On Error GoTo ErrHandle

   Select Case docStatus
      Case CONST_RETURN_DOC_STATUS_O
         DecodeDocStatus = "จัดทำเอกสาร"
      Case CONST_RETURN_DOC_STATUS_S
         DecodeDocStatus = "ส่งคลังพัสดุ"
      Case CONST_RETURN_DOC_STATUS_C
         DecodeDocStatus = "รับแล้ว"
      Case Else
         DecodeDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Sub CalculatePrice()
On Error GoTo ErrHandle
   
   If Len(Trim$(txtReturnPrice.Text)) = 0 Or Len(Trim$(txtReturnQuantity.Text)) = 0 Then
      txtReturnTotalPrice.Text = "0.00"
      GoTo BEFORE_EXIT
   End If
   
   txtReturnTotalPrice.Text = Format_Number(CDbl(Format_Number(txtReturnPrice.Text, 2, False)) * CDbl(Format_Number(txtReturnQuantity.Text, 0, False)))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculatePrice")
   err.Raise gErrhandler.LastErrNo, "CalculatePrice", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateMapping()
On Error GoTo ErrHandle
   
   If GetLenght(txtReturnUnitName.Text) > 0 And GetLenght(txtGradeUnitName.Text) > 0 And GetLenght(txtReturnQuantity.Text) > 0 Then
      lblMapping.Caption = "0 " & txtReturnUnitName.Text & " = 0 " & txtGradeUnitName.Text
   Else
      lblMapping.Caption = ""
      GoTo BEFORE_EXIT
   End If
   
   If mMapQTY <> "" Then
      lblMapping.Caption = txtReturnQuantity.Text & " " & txtReturnUnitName.Text & " = " & Format_Number(CDbl(txtReturnQuantity.Text) * CDbl(mMapQTY), 2, True) & " " & txtGradeUnitName.Text
   Else
      lblMapping.Caption = "ไม่มีการ Mapping น้ำมัน"
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateMapping")
   err.Raise gErrhandler.LastErrNo, "CalculateMapping", gErrhandler.LastErrMsg
End Sub
