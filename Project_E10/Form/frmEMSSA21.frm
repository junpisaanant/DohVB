VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA21 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7245
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11775
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7245
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10255
      TabIndex        =   30
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1485
      TabIndex        =   29
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   105
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การเสนอราคา"
      Height          =   6675
      Left            =   0
      TabIndex        =   31
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการเสนอราคา"
         Height          =   4815
         Left            =   30
         TabIndex        =   40
         Top             =   1380
         Width           =   11415
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   1215
            Left            =   45
            TabIndex        =   46
            Top             =   3540
            Width           =   11295
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   10050
               TabIndex        =   23
               Top             =   75
               Width           =   1230
            End
            Begin EMS.SmartTextBox txtOfficeMatName 
               Height          =   315
               Left            =   2850
               TabIndex        =   18
               TabStop         =   0   'False
               Top             =   480
               Width           =   2265
               _ExtentX        =   3995
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin EMS.SmartTextBox txtQuantity 
               Height          =   315
               Left            =   5355
               TabIndex        =   14
               TabStop         =   0   'False
               Top             =   75
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               InputStyle      =   6
               MaxValue        =   999999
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
            Begin EMS.SmartTextBox txtOfficeMatMakeCode 
               Height          =   315
               Left            =   1035
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   90
               Width           =   570
               _ExtentX        =   1005
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtOfficeMatMakeName 
               Height          =   315
               Left            =   1635
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   90
               Width           =   3120
               _ExtentX        =   5503
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtOfficeMatCode 
               Height          =   315
               Left            =   1035
               TabIndex        =   17
               TabStop         =   0   'False
               Top             =   480
               Width           =   1800
               _ExtentX        =   3175
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   9999999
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
            Begin EMS.SmartTextBox txtOfferPrice 
               Height          =   315
               Left            =   7545
               TabIndex        =   15
               Top             =   75
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   999999999.99
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtNegoPrice1 
               Height          =   315
               Left            =   7545
               TabIndex        =   19
               Top             =   435
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   999999999.99
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtNegoPrice2 
               Height          =   315
               Left            =   7545
               TabIndex        =   21
               Top             =   795
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   999999999.99
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtTotalOfferPrice 
               Height          =   315
               Left            =   8595
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   75
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   2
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
            Begin EMS.SmartTextBox txtTotalNegoPrice1 
               Height          =   315
               Left            =   8595
               TabIndex        =   20
               TabStop         =   0   'False
               Top             =   435
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   2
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
            Begin EMS.SmartTextBox txtTotalNegoPrice2 
               Height          =   315
               Left            =   8595
               TabIndex        =   22
               TabStop         =   0   'False
               Top             =   795
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   2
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
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสยี่ห้อพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   45
               TabIndex        =   53
               Top             =   90
               Width           =   900
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อรองครั้งที่ 2 หน่วยละ"
               Height          =   255
               Left            =   5385
               TabIndex        =   51
               Top             =   795
               Width           =   2115
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   -15
               TabIndex        =   50
               Top             =   480
               Width           =   1005
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   4815
               TabIndex        =   49
               Top             =   75
               Width           =   495
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาเสนอ หน่วยละ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   5925
               TabIndex        =   48
               Top             =   75
               Width           =   1575
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อรอง หน่วยละ"
               Height          =   255
               Left            =   6045
               TabIndex        =   47
               Top             =   435
               Width           =   1455
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2940
            Left            =   60
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   240
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   5186
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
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
            FormatStyle(1)  =   "frmEMSSA21.frx":0000
            FormatStyle(2)  =   "frmEMSSA21.frx":015C
            FormatStyle(3)  =   "frmEMSSA21.frx":020C
            FormatStyle(4)  =   "frmEMSSA21.frx":02C0
            FormatStyle(5)  =   "frmEMSSA21.frx":0398
            FormatStyle(6)  =   "frmEMSSA21.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA21.frx":0530
         End
         Begin EMS.SmartTextBox txtTotalColOfferPrice 
            Height          =   315
            Left            =   7500
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   3225
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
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
         Begin EMS.SmartTextBox txtTotalColNegoPrice 
            Height          =   315
            Left            =   9945
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   3225
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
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
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อรอง"
            Height          =   255
            Left            =   8940
            TabIndex        =   42
            Top             =   3225
            Width           =   915
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาเสนอ"
            Height          =   255
            Left            =   6330
            TabIndex        =   41
            Top             =   3225
            Width           =   1095
         End
      End
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9720
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   6435
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   3750
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   690
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin EMS.SmartTextBox txtF122Date 
         Height          =   315
         Left            =   4740
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   300
         Width           =   975
         _ExtentX        =   1720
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
      Begin EMS.SmartTextBox txtF122No 
         Height          =   315
         Left            =   1500
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   300
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtBidDate 
         Height          =   315
         Left            =   6855
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   300
         Width           =   975
         _ExtentX        =   1720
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
      Begin EMS.SmartTextBox txtSuppilerName 
         Height          =   315
         Left            =   1995
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1020
         Width           =   5835
         _ExtentX        =   10292
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   8910
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   660
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1500
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   660
         Width           =   6330
         _ExtentX        =   11165
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtSuppilerCode 
         Height          =   315
         Left            =   1500
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1020
         Width           =   465
         _ExtentX        =   820
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtVatRate 
         Height          =   315
         Left            =   10950
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1020
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtVatType 
         Height          =   315
         Left            =   8910
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtBidTime 
         Height          =   315
         Left            =   8910
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   300
         Width           =   585
         _ExtentX        =   1032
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   11295
         TabIndex        =   54
         Top             =   1080
         Width           =   120
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ภาษี"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8565
         TabIndex        =   52
         Top             =   1020
         Width           =   300
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   480
         TabIndex        =   45
         Top             =   660
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-01"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   7530
         TabIndex        =   44
         Top             =   660
         Width           =   1335
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผู้เสนอราคา"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   43
         Top             =   1020
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประกาศสอบราคาที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   39
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   4065
         TabIndex        =   38
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เปิดซองวันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4950
         TabIndex        =   37
         Top             =   300
         Width           =   1875
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เวลา"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8535
         TabIndex        =   36
         Top             =   300
         Width           =   315
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   35
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8730
         TabIndex        =   34
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2985
         TabIndex        =   33
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   165
         TabIndex        =   32
         Top             =   6300
         Width           =   855
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSA21"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA21"
Private Const FORM_TITLE = "การเสนอราคา"
Private Const SCREEN_ID = "EMSSA21"

Private iMode As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mF122_ID As String
Private mSUPPLIER_ID As String
Private mF122_R_ID As String
Private mVAT_TYPE As String

Private Type F122_D_DOC_INFO_TYPE
   F122_R_ID As String
   
   OFFICE_MAKE_ID As String
   OFFICE_MAKE_CODE As String
   OFFICE_MAKE_NAME As String
   
   TOTAL_OFFER_PRICE As String
   TOTAL_NEGO_PRICE As String
   TOTAL_NEGO_PRICE_1 As String
   TOTAL_NEGO_PRICE_2 As String
End Type
Private mF122_D_DocInfo As F122_D_DOC_INFO_TYPE

Private Type F122_R_PRICE_INFO_TYPE
   TOT_VAT_AMT As Double

   TOT_OFFER_AMT As Double
   TOT_NEGO_AMT As Double
   TOT_OFFER_AMT_NOVAT As Double
   TOT_NEGO_AMT_NOVAT As Double
End Type
Private F122_R_PriceInfo As F122_R_PRICE_INFO_TYPE

Private Enum GCOL
   C_ORDER_NO = 0
   
   C_QUANTITY_DISP
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   
   C_OFFER_PRICE_DISP
   C_TOTAL_OFFER_PRICE ' Display
   C_NEGO_PRICE_DISP
   C_TOTAL_NEGO_PRICE ' Display
   
   'Hidden Data
   C_F122_ID
   C_F122_ORDER_NO
   
   C_SUPPLIER_ID
   C_SUPPLIER_CODE
   C_SUPPLIER_NAME
   C_SUPPLIER_ADDRESS
   
   C_VAT_TYPE
   C_VAT_RATE
   
   C_OFFICE_MAT_ID
   
   C_UNIT_ID
   C_UNIT_CODE
   
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_MAKE_NAME
   
   C_QUANTITY
   C_OFFER_PRICE
   C_NEGO_PRICE
   C_NEGO_PRICE_1
   C_NEGO_PRICE_2
   
   C_COUNT
End Enum

Private blnRequireCommit As Boolean
Private blnNormalExit As Boolean
Private blnHaveZero As Boolean

Private m_BlnReadOnly As Boolean

Private lngSin As Long, lngSout As Long
Private lngRowCount As Long
Private pData() As String
Private clsPipe As clsPipeData
Private mF122_R_Data() As Variant

Public Event UnloadForm()

Public Property Let lF122_ID(pValue As String)
   mF122_ID = pValue
End Property

Public Property Let lSUPPLIER_ID(pValue As String)
   mSUPPLIER_ID = pValue
End Property

Public Property Let lDETAIL_DATA(pValue() As Variant)
   mF122_R_Data = pValue
End Property

Public Property Let lREAD_ONLY(pValue As Boolean)
   m_BlnReadOnly = pValue
End Property

Public Property Get gNORMAL_EXIT() As Boolean
   gNORMAL_EXIT = blnNormalExit
End Property

Public Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim pData() As String
   Dim i As Long
   
   Dim dblTotalOfferPrice As Double
   Dim dblTotalNegoPrice As Double
   
   Dim in_SERVICE_OPTION As String: in_SERVICE_OPTION = "1"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
        
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", mF122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_ID", mSUPPLIER_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E10_GetF122_R", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
                              
   mF122_ID = SASDGetValue(gSaSc, lngSout, "F122_ID")
   mF122_R_ID = SASDGetValue(gSaSc, lngSout, "F122_R_ID")
   mVAT_TYPE = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
                              
   txtF122No.Text = SASDGetValue(gSaSc, lngSout, "F122_NO")
   txtF101No.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   
   txtF122Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F122_DATE"))
   txtBidDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "BID_DATE"), , True)
   txtBidTime.Text = SASDGetValue(gSaSc, lngSout, "BID_TIME")
   
   txtRemark.Text = SASDGetValue(gSaSc, lngSout, "REMARK")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   txtSuppilerCode.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_CODE")
   txtSuppilerName.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   txtVatType.Text = DecodeVatType(SASDGetValue(gSaSc, lngSout, "VAT_TYPE"))
   txtVatRate.Text = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
                  
   mCArray.Clear
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
               
   dblTotalOfferPrice = 0
   dblTotalNegoPrice = 0
               
   ReDim pData((GCOL.C_COUNT + 3) - 1) As String
   Set clsPipe = New clsPipeData
   With clsPipe
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_F122_ORDER_NO, "F122_ORDER_NO")
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_OFFER_PRICE, "OFFER_PRICE")
      Call .SetValue(GCOL.C_NEGO_PRICE, "NEGO_PRICE")
      Call .SetValue(GCOL.C_NEGO_PRICE_1, "NEGO_PRICE_1")
      Call .SetValue(GCOL.C_NEGO_PRICE_2, "NEGO_PRICE_2")

      For i = 1 To lngRowCount
         pData(GCOL.C_ORDER_NO) = CStr(i)
      
         pData(GCOL.C_F122_ORDER_NO) = .GetValue(GCOL.C_F122_ORDER_NO)
         pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         pData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         pData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         
         pData(GCOL.C_QUANTITY) = .GetValue(GCOL.C_QUANTITY)
         pData(GCOL.C_OFFER_PRICE) = .GetValue(GCOL.C_OFFER_PRICE)
         pData(GCOL.C_NEGO_PRICE) = .GetValue(GCOL.C_NEGO_PRICE)
         pData(GCOL.C_NEGO_PRICE_1) = .GetValue(GCOL.C_NEGO_PRICE_1)
         pData(GCOL.C_NEGO_PRICE_2) = .GetValue(GCOL.C_NEGO_PRICE_2)
      
         'Transformation Zone
         pData(GCOL.C_QUANTITY_DISP) = Format_Number(pData(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_OFFER_PRICE_DISP) = Format_Number(pData(GCOL.C_OFFER_PRICE))
         pData(GCOL.C_NEGO_PRICE_DISP) = Format_Number(pData(GCOL.C_NEGO_PRICE))
         
         pData(GCOL.C_TOTAL_OFFER_PRICE) = Format_Number(val(pData(GCOL.C_QUANTITY)) * pData(GCOL.C_OFFER_PRICE))
         pData(GCOL.C_TOTAL_NEGO_PRICE) = Format_Number(val(pData(GCOL.C_QUANTITY)) * pData(GCOL.C_NEGO_PRICE))
         
         dblTotalOfferPrice = dblTotalOfferPrice + CDBL_EX(pData(GCOL.C_TOTAL_OFFER_PRICE))
         dblTotalNegoPrice = dblTotalNegoPrice + CDBL_EX(pData(GCOL.C_TOTAL_NEGO_PRICE))
      
         mCArray.Add pData
      Next i
      
   End With
   
   mCGridEx.Rebind
   
   txtTotalColOfferPrice.Text = Format_Number(dblTotalOfferPrice)
   txtTotalColNegoPrice.Text = Format_Number(dblTotalNegoPrice)
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function CDBL_EX(strTemp As String) As Double
   On Error GoTo ErrHandle
   
   CDBL_EX = CDbl(IIf(strTemp <> "", strTemp, "0"))
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDBL_EX")
   Err.Raise gErrhandler.LastErrNo, "CDBL_EX", gErrhandler.LastErrMsg
End Function

Private Function DecodeVatType(ByVal pVatTypeCode As String) As String
On Error GoTo ErrHandle

   Select Case pVatTypeCode
      Case VAT_TYPE_INCLUDE_VAT
         DecodeVatType = VAT_TYPE_INCLUDE_VAT_DESC
      Case VAT_TYPE_EXCLUDE_VAT
         DecodeVatType = VAT_TYPE_EXCLUDE_VAT_DESC
      Case VAT_TYPE_NO_VAT
         DecodeVatType = VAT_TYPE_NO_VAT_DESC
      Case Else
         DecodeVatType = VAT_TYPE_INCLUDE_VAT_DESC
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeVatType")
   Err.Raise gErrhandler.LastErrNo, "DecodeVatType", gErrhandler.LastErrMsg
End Function

Private Sub FillDetail()
   On Error GoTo ErrHandle

   Dim iRow As Long
   Dim lngQuantity As Long
   
   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   iRow = grdData.RowIndex(grdData.row)
   
   'Description -------------------------------------------------------------
   txtOfficeMatCode.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_CODE)
   txtOfficeMatName.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_NAME)
   
   txtOfficeMatMakeCode.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_MAKE_CODE)
   txtOfficeMatMakeName.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_MAKE_NAME)
   
   'Prices ------------------------------------------------------------------
   lngQuantity = CLng(mCArray(grdData.row, GCOL.C_QUANTITY))
   txtQuantity.Text = CStr(lngQuantity)
      
   txtOfferPrice.Text = mCArray(iRow, GCOL.C_OFFER_PRICE)
   txtNegoPrice1.Text = mCArray(iRow, GCOL.C_NEGO_PRICE_1)
   txtNegoPrice2.Text = mCArray(iRow, GCOL.C_NEGO_PRICE_2)
   
   If Trim$(txtOfferPrice.Text) <> "" Then
      txtTotalOfferPrice.Text = CStr(lngQuantity * CDBL_EX(txtOfferPrice.Text))
   End If
   If Trim$(txtNegoPrice1.Text) <> "" Then
      txtTotalNegoPrice1.Text = CStr(lngQuantity * CDBL_EX(txtNegoPrice1.Text))
   End If
   If Trim$(txtNegoPrice2.Text) <> "" Then
      txtTotalNegoPrice2.Text = CStr(lngQuantity * CDBL_EX(txtNegoPrice2.Text))
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub FindMin(ByRef str1 As String, ByRef str2 As String, ByRef str3 As String, ByRef sAnswer As String)
   On Error GoTo ErrHandle

   If ((str1 = "") Or (str1 = "0")) Then
      str1 = "0.00"
   End If
   If ((str2 = "") Or (str2 = "0")) Then
      str2 = "0.00"
   End If
   If ((str3 = "") Or (str3 = "0")) Then
      str3 = "0.00"
   End If
      
   If str3 <> "0.00" Then
      sAnswer = str3
      GoTo BEFORE_EXIT
   ElseIf str2 <> "0.00" Then
      sAnswer = str2
      GoTo BEFORE_EXIT
   Else
      sAnswer = str1
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindMin")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitCtrlPersmission()
   On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   
   cmdEditDetail.tag = "CONFIRM"
   
   Call SetTagPermission(Me, SCREEN_ID, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlPersmission")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlPersmission", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter) 'NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 2, jgexAlignLeft) 'UNIT_SHORT_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft) 'PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการพัสดุ", 5, jgexAlignLeft) 'PART_NAME
      
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ", 4, jgexAlignRight) 'OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ (รวม) ", 4, jgexAlignRight) 'TOTAL_OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว", 4, jgexAlignRight) 'FINAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว (รวม) ", 4, jgexAlignRight) 'TOTAL_NEGO_PRICE
      
   m_TotalWidth = 30

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   With grdData.Columns
      .Item(1).Width = 510
      .Item(2).Width = 630
      .Item(3).Width = 705
      .Item(4).Width = 1095
      .Item(5).Width = 1935
      .Item(6).Width = 1065
      .Item(7).Width = 1500
      .Item(8).Width = 1500
      .Item(9).Width = 1800
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitUI()
   On Error GoTo ErrHandle

   cmdApprove.Top = cmdExit.Top

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitUI")
   Err.Raise gErrhandler.LastErrNo, "InitUI", gErrhandler.LastErrMsg
End Sub

Private Function PrepareData() As Boolean
On Error GoTo ErrHandle
   Dim strTemp As String
   Dim dblVatRate As Double
   Dim dblTotColOfferAmt As Double
   Dim dblTotColNegoAmt As Double
   Dim dblTotOfferAmt As Double
   Dim dblTotNegoAmt As Double
   
   dblVatRate = CDBL_EX(Trim$(txtVatRate.Text))

   If mVAT_TYPE = VAT_TYPE_INCLUDE_VAT Then
      'CAL -
      strTemp = UnFormat_Number(txtTotalColOfferPrice.Text)
      F122_R_PriceInfo.TOT_OFFER_AMT_NOVAT = CStr((CDBL_EX(strTemp) * 100) / (100 + dblVatRate))
      
      strTemp = UnFormat_Number(txtTotalColNegoPrice.Text)
      F122_R_PriceInfo.TOT_NEGO_AMT_NOVAT = CStr((CDBL_EX(strTemp) * 100) / (100 + dblVatRate))
      '
      strTemp = UnFormat_Number(txtTotalColOfferPrice.Text)
      F122_R_PriceInfo.TOT_OFFER_AMT = Format_Number(strTemp, 2, False)
      
      strTemp = UnFormat_Number(txtTotalColNegoPrice.Text)
      F122_R_PriceInfo.TOT_NEGO_AMT = Format_Number(strTemp, 2, False)
   
   ElseIf mVAT_TYPE = VAT_TYPE_EXCLUDE_VAT Then
      '
      strTemp = CDBL_EX(UnFormat_Number(txtTotalColOfferPrice.Text))
      F122_R_PriceInfo.TOT_OFFER_AMT_NOVAT = Format_Number(strTemp, 2, False)
      
      strTemp = CDBL_EX(UnFormat_Number(txtTotalColNegoPrice.Text))
      F122_R_PriceInfo.TOT_NEGO_AMT_NOVAT = Format_Number(strTemp, 2, False)
      
      'CAL +
      strTemp = Trim$(txtTotalColOfferPrice.Text)
      F122_R_PriceInfo.TOT_OFFER_AMT = CStr(CDBL_EX(strTemp) + ((CDBL_EX(strTemp) * dblVatRate) / 100))
      
      strTemp = Trim$(txtTotalColNegoPrice.Text)
      F122_R_PriceInfo.TOT_NEGO_AMT = CStr(CDBL_EX(strTemp) + ((CDBL_EX(strTemp) * dblVatRate) / 100))
   
   ElseIf mVAT_TYPE = VAT_TYPE_NO_VAT Then
      '
      F122_R_PriceInfo.TOT_OFFER_AMT = val(UnFormat_Number(txtTotalColOfferPrice.Text))
      F122_R_PriceInfo.TOT_OFFER_AMT_NOVAT = val(UnFormat_Number(txtTotalColOfferPrice.Text))
      
      '
      F122_R_PriceInfo.TOT_NEGO_AMT = val(UnFormat_Number(txtTotalColNegoPrice.Text))
      F122_R_PriceInfo.TOT_NEGO_AMT_NOVAT = val(UnFormat_Number(txtTotalColNegoPrice.Text))
   
   End If
   
   F122_R_PriceInfo.TOT_VAT_AMT = CStr(F122_R_PriceInfo.TOT_NEGO_AMT - F122_R_PriceInfo.TOT_NEGO_AMT_NOVAT)
   
   ' Trim fraction number
   F122_R_PriceInfo.TOT_OFFER_AMT = Format_Number(F122_R_PriceInfo.TOT_OFFER_AMT, 2, False)
   F122_R_PriceInfo.TOT_NEGO_AMT = Format_Number(F122_R_PriceInfo.TOT_NEGO_AMT, 2, False)
   F122_R_PriceInfo.TOT_OFFER_AMT_NOVAT = Format_Number(F122_R_PriceInfo.TOT_OFFER_AMT_NOVAT, 2, False)
   F122_R_PriceInfo.TOT_NEGO_AMT_NOVAT = Format_Number(F122_R_PriceInfo.TOT_NEGO_AMT_NOVAT, 2, False)
   F122_R_PriceInfo.TOT_VAT_AMT = Format_Number(F122_R_PriceInfo.TOT_VAT_AMT, 2, False)
   
   PrepareData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrepareData")
   Err.Raise gErrhandler.LastErrNo, "PrepareData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(enScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle
   
   If m_BlnReadOnly Then
      cmdApprove.Enabled = False
      cmdCancel.Enabled = False
      txtOfferPrice.Enabled = False
      txtTotalOfferPrice.Enabled = False
      txtTotalColOfferPrice.Enabled = False
      txtNegoPrice1.Enabled = False
      txtNegoPrice2.Enabled = False
      txtTotalNegoPrice1.Enabled = False
      txtTotalNegoPrice2.Enabled = False
      txtTotalColNegoPrice.Enabled = False
      cmdEditDetail.Enabled = False
   Else
      Select Case enScrMode
         Case Initial ' Just in case
            txtOfferPrice.Locked = True
            txtNegoPrice1.Locked = True
            txtNegoPrice2.Locked = True
            
            cmdEditDetail.Enabled = False
            
            cmdApprove.Enabled = False
            cmdCancel.Enabled = False
            
            cmdCancel.Visible = False
            cmdApprove.Visible = False
            cmdExit.Visible = True

         Case Ready
            txtOfferPrice.Locked = False
            txtNegoPrice1.Locked = False
            txtNegoPrice2.Locked = False
            
            cmdEditDetail.Enabled = cBoolTag(cmdEditDetail.tag)
         
            cmdApprove.Enabled = False Or blnRequireCommit 'useless 0 + A = A
            cmdCancel.Enabled = False Or blnRequireCommit
            
            cmdCancel.Visible = True
            cmdApprove.Visible = True
      End Select

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle
   Dim sUSER_NAME As String
   
   UpdateData = False
      
   sUSER_NAME = gUser.UserName
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", mF122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F122_R_ID", mF122_R_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMT_OFFER", CStr(F122_R_PriceInfo.TOT_OFFER_AMT)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMT_NEGO", CStr(F122_R_PriceInfo.TOT_NEGO_AMT)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMT_OFFER_NOVAT", CStr(F122_R_PriceInfo.TOT_OFFER_AMT_NOVAT)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMT_NEGO_NOVAT", CStr(F122_R_PriceInfo.TOT_NEGO_AMT_NOVAT)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "VAT_AMT", CStr(F122_R_PriceInfo.TOT_VAT_AMT)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   
   'Input Detail
   If Not SASDAddVarPipe(gSaSc, lngSin, "OFFICE_MAT_ID", mCArray, GCOL.C_OFFICE_MAT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "OFFER_PRICE", mCArray, GCOL.C_OFFER_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "NEGO_PRICE", mCArray, GCOL.C_NEGO_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "NEGO_PRICE_1", mCArray, GCOL.C_NEGO_PRICE_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "NEGO_PRICE_2", mCArray, GCOL.C_NEGO_PRICE_2) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", CStr(mCArray.ItemCount)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_ARREAR", IIf(blnHaveZero, "Y", "N")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E10_UpdF122_Price", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   UpdateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData_Detail() As Boolean
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim lngQuantity As Long
   Dim dblNegoPrice1 As Double
   Dim dblNegoPrice2 As Double
   
   If m_BlnReadOnly Then
      GoTo BEFORE_EXIT
   End If
   
   iRow = grdData.RowIndex(grdData.row)
   
   If Not Validate_Decimal(txtOfferPrice.Text) Then GoTo BEFORE_EXIT
   If Not Validate_Decimal(txtNegoPrice1.Text) Then GoTo BEFORE_EXIT
   If Not Validate_Decimal(txtNegoPrice2.Text) Then GoTo BEFORE_EXIT
   
   '---------------------------- UPDATE GRID ARRAY -------------------------------------
   lngQuantity = mCArray(iRow, GCOL.C_QUANTITY)
   
   '--- Offer Price
   mCArray(iRow, GCOL.C_OFFER_PRICE) = UnFormat_Number(txtOfferPrice.Text)
   mCArray(iRow, GCOL.C_OFFER_PRICE_DISP) = Format_Number(txtOfferPrice.Text)
   mCArray(iRow, GCOL.C_TOTAL_OFFER_PRICE) = Format_Number(txtTotalOfferPrice.Text)
   
   '--- Nego Price 1
   mCArray(iRow, GCOL.C_NEGO_PRICE_1) = UnFormat_Number(txtNegoPrice1.Text)
   dblNegoPrice1 = val(mCArray(iRow, GCOL.C_NEGO_PRICE_1))
   
   '--- Nego Price 2
   mCArray(iRow, GCOL.C_NEGO_PRICE_2) = UnFormat_Number(txtNegoPrice2.Text)
   dblNegoPrice2 = val(mCArray(iRow, GCOL.C_NEGO_PRICE_2))
   
   
   If dblNegoPrice1 = 0 Then
      mCArray(iRow, GCOL.C_NEGO_PRICE) = mCArray(iRow, GCOL.C_OFFER_PRICE)
      mCArray(iRow, GCOL.C_NEGO_PRICE_DISP) = mCArray(iRow, GCOL.C_OFFER_PRICE_DISP)
      mCArray(iRow, GCOL.C_TOTAL_NEGO_PRICE) = mCArray(iRow, GCOL.C_TOTAL_OFFER_PRICE)
   Else
      If dblNegoPrice2 = 0 Then
         mCArray(iRow, GCOL.C_NEGO_PRICE_DISP) = Format_Number(CStr(dblNegoPrice1))
         mCArray(iRow, GCOL.C_NEGO_PRICE) = CStr(dblNegoPrice1)
         mCArray(iRow, GCOL.C_TOTAL_NEGO_PRICE) = Format_Number(CStr(dblNegoPrice1 * lngQuantity))
      Else
         mCArray(iRow, GCOL.C_NEGO_PRICE_DISP) = Format_Number(CStr(dblNegoPrice2))
         mCArray(iRow, GCOL.C_NEGO_PRICE) = CStr(dblNegoPrice2)
         mCArray(iRow, GCOL.C_TOTAL_NEGO_PRICE) = Format_Number(CStr(dblNegoPrice2 * lngQuantity))
      End If
   End If
      
   mCGridEx.RefreshRowIndex (iRow)
   '-----------------------------------------------------------------------------------
      
   Call Calc_GridTotalPrices

   blnRequireCommit = True
   UpdateData_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData_Detail")
   Err.Raise gErrhandler.LastErrNo, "UpdateData_Detail", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   
   ValidateData = False
      
   If Trim$(txtOfferPrice.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "ราคาเสนอ หน่วยละ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With txtOfferPrice
        If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
   On Error GoTo ErrHandle

   ValidateDetail = False

   If Trim$(txtOfferPrice.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "ราคาเสนอ หน่วยละ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With txtOfferPrice
        If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtNegoPrice1.Text)) = 0 Then
      If val(UnFormat_Number(txtNegoPrice2.Text)) <> 0 Then
         Call MsgBox(GetMsg(Missing_Data, "ราคาต่อรอง หน่วยละ"), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         With txtNegoPrice1
           If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function Validate_Decimal(ByVal pData As String) As Boolean
On Error GoTo ErrHandle

   Dim sFraction As String

   If val(UnFormat_Number(pData)) > val(gConstFormat_16Digit) Then
      GoTo BEFORE_EXIT
   End If
   
   If InStr(1, pData, ".") Then
      sFraction = Split(pData, ".")(1)
   End If
   If Len(sFraction) > 2 Then
      GoTo BEFORE_EXIT
   End If
   
   Validate_Decimal = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Decimal")
   Err.Raise gErrhandler.LastErrNo, "Validate_Decimal", gErrhandler.LastErrMsg
End Function

Private Function Validate_OfferPrice() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim tmpNumber As Double
   
   Validate_OfferPrice = False

   If m_BlnReadOnly Then
      Validate_OfferPrice = True
      GoTo BEFORE_EXIT
   End If
   
   blnHaveZero = False
   If mCArray.ItemCount > 0 Then
      For i = 1 To mCArray.ItemCount
         If UnFormat_Number(mCArray(i, GCOL.C_OFFER_PRICE)) = 0 Then
            blnHaveZero = True
         End If
         If blnHaveZero Then Exit For
      Next i
   End If
   
   If blnHaveZero Then
      If MsgBox("มีรายการที่ยังไม่ได้ระบุราคาเสนอ ต้องการยืนยันการแก้ไขราคาหรือไม่", _
         vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         mLock.UnlockUI
         With txtOfferPrice
            If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_OfferPrice = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_OfferPrice")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Calc_GridTotalPrices()
On Error GoTo ErrHandle
Dim i As Long
Dim dblTotalOfferPrice As Double
Dim dblTotalNegoPrice As Double

   For i = 1 To mCArray.ItemCount
      dblTotalOfferPrice = dblTotalOfferPrice + val(UnFormat_Number(mCArray(i, GCOL.C_TOTAL_OFFER_PRICE)))
      dblTotalNegoPrice = dblTotalNegoPrice + val(UnFormat_Number(mCArray(i, GCOL.C_TOTAL_NEGO_PRICE)))
   Next i
   
   txtTotalColOfferPrice.Text = CStr(dblTotalOfferPrice)
   txtTotalColNegoPrice.Text = CStr(dblTotalNegoPrice)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calc_GridTotalPrices")
   Err.Raise gErrhandler.LastErrNo, "Calc_GridTotalPrices", gErrhandler.LastErrMsg
End Sub

Private Sub Calc_TotalPrices()
On Error GoTo ErrHandle

   Dim iRow As Long
   Dim lngQuantity As Long
   
   iRow = grdData.RowIndex(grdData.row)
   lngQuantity = mCArray(iRow, GCOL.C_QUANTITY)
   
   txtTotalOfferPrice.Text = CStr(lngQuantity * val(UnFormat_Number(txtOfferPrice.Text)))
   txtTotalNegoPrice1.Text = CStr(lngQuantity * val(UnFormat_Number(txtNegoPrice1.Text)))
   txtTotalNegoPrice2.Text = CStr(lngQuantity * val(UnFormat_Number(txtNegoPrice2.Text)))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calc_TotalPrices")
   Err.Raise gErrhandler.LastErrNo, "Calc_TotalPrices", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '!!! Must Call InitCtrlPersmission Before InitForm_Stype !!!
   Call InitCtrlPersmission
   Call InitForm_Style(Me, True, True, True)
   Call InitUI
   Call InitGrid
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
   blnRequireCommit = False
   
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSSA21 = Nothing
   
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not Validate_OfferPrice Then GoTo BEFORE_EXIT
   If Not PrepareData Then GoTo BEFORE_EXIT
   If Not UpdateData Then GoTo BEFORE_EXIT
   
   Call LoadData
   blnRequireCommit = False
   
   iMode = Ready
   Call SetLocalMode(iMode)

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
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   blnRequireCommit = False
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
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

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   If Not UpdateData_Detail Then GoTo BEFORE_EXIT
   
   Call FillDetail
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   With grdData
     If .Visible And .Enabled Then .SetFocus
   End With
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditGrid_Click")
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

   If blnRequireCommit Then
      MsgBox "กรุณา ยืนยัน/ยกเลิก รายการก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   blnNormalExit = True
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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   Dim sTEMP As String
   
   Call FillDetail
   
   mLock.UnlockUI
   With txtOfferPrice
      If .Visible And .Enabled Then .SetFocus
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNegoPrice1_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Decimal(txtNegoPrice2.Text) Then GoTo BEFORE_EXIT
   Call Calc_TotalPrices
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtNegoPrice1_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNegoPrice2_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate_Decimal(txtNegoPrice2.Text) Then GoTo BEFORE_EXIT
   Call Calc_TotalPrices

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtNegoPrice2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfferPrice_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Decimal(txtOfferPrice.Text) Then GoTo BEFORE_EXIT
   Call Calc_TotalPrices

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfferPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


