VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA12 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   9165
   ClientLeft      =   465
   ClientTop       =   1020
   ClientWidth     =   13500
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9165
   ScaleWidth      =   13500
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   11700
      Begin VB.OptionButton optFlagRequest 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ซื้อเข้าคลังพัสดุ"
         Height          =   315
         Index           =   1
         Left            =   2745
         TabIndex        =   34
         Top             =   300
         Width           =   1365
      End
      Begin VB.OptionButton optFlagRequest 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ซื้อมาจ่ายไป"
         Height          =   315
         Index           =   0
         Left            =   1335
         TabIndex        =   33
         Top             =   300
         Width           =   1245
      End
      Begin VB.CommandButton cmdF102No 
         Caption         =   "..."
         Height          =   315
         Left            =   3270
         TabIndex        =   32
         Top             =   660
         Width           =   375
      End
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   120
         TabIndex        =   23
         Top             =   6120
         Width           =   11400
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   510
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3360
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   6330
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   9450
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   30
            TabIndex        =   31
            Top             =   60
            Width           =   435
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2670
            TabIndex        =   30
            Top             =   60
            Width           =   645
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8490
            TabIndex        =   29
            Top             =   60
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5610
            TabIndex        =   28
            Top             =   60
            Width           =   675
         End
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   2250
         Width           =   7485
         _ExtentX        =   13203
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
      Begin EMS.SmartTextBox txtF102No 
         Height          =   315
         Left            =   1335
         TabIndex        =   35
         Top             =   660
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtSectionName 
         Height          =   315
         Left            =   1335
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   1035
         Width           =   6180
         _ExtentX        =   10901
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
      Begin EMS.SmartTextBox txtSectionFrom 
         Height          =   315
         Left            =   1335
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   1410
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1335
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1785
         Width           =   9045
         _ExtentX        =   15954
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
      Begin EMS.SmartTextBox txtSectionTo 
         Height          =   315
         Left            =   5010
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   1410
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtF102Date 
         Height          =   315
         Left            =   5010
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   660
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtConsigneeDate 
         Height          =   315
         Left            =   7365
         TabIndex        =   88
         TabStop         =   0   'False
         Top             =   660
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3400
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   2640
         Width           =   11460
         Begin VB.Frame fraDetail 
            BackColor       =   &H00E8EFE0&
            Height          =   1425
            Left            =   120
            TabIndex        =   10
            Top             =   1890
            Width           =   11200
            Begin EMS.SmartTextBox txtQuantity 
               Height          =   315
               Left            =   7440
               TabIndex        =   11
               TabStop         =   0   'False
               Top             =   990
               Width           =   795
               _ExtentX        =   1402
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   6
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
            Begin EMS.SmartTextBox txtOrderNo 
               Height          =   315
               Left            =   1320
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   240
               Width           =   600
               _ExtentX        =   1058
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   9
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
               Left            =   1320
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   615
               Width           =   1500
               _ExtentX        =   2646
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
            Begin EMS.SmartTextBox txtOfficeMatName 
               Height          =   315
               Left            =   2850
               TabIndex        =   14
               TabStop         =   0   'False
               Top             =   615
               Width           =   5405
               _ExtentX        =   9525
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
            Begin EMS.SmartTextBox txtOfficeMatTypeCode 
               Height          =   315
               Left            =   3255
               TabIndex        =   15
               TabStop         =   0   'False
               Top             =   240
               Width           =   400
               _ExtentX        =   714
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
            Begin EMS.SmartTextBox txtOfficeMatTypeName 
               Height          =   315
               Left            =   3685
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   240
               Width           =   4570
               _ExtentX        =   8070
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
            Begin EMS.SmartTextBox txtMatMakeName 
               Height          =   315
               Left            =   2130
               TabIndex        =   90
               TabStop         =   0   'False
               Top             =   990
               Width           =   3795
               _ExtentX        =   6694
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
            Begin EMS.SmartTextBox txtMatMakeCode 
               Height          =   315
               Left            =   1320
               TabIndex        =   91
               TabStop         =   0   'False
               Top             =   990
               Width           =   780
               _ExtentX        =   1376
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
            Begin VB.Label lblOfficeMatType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2310
               TabIndex        =   20
               Top             =   240
               Width           =   870
            End
            Begin VB.Label lblOfficeMat 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   19
               Top             =   600
               Width           =   960
            End
            Begin VB.Label lblOrderNo 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลำดับที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   780
               TabIndex        =   18
               Top             =   240
               Width           =   480
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "ยี่ห้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   930
               TabIndex        =   92
               Top             =   990
               Width           =   300
            End
            Begin VB.Label lblQuantity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่ขอเบิก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   6285
               TabIndex        =   17
               Top             =   990
               Width           =   1065
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1635
            Left            =   120
            TabIndex        =   21
            Top             =   240
            Width           =   11200
            _ExtentX        =   19764
            _ExtentY        =   2884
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSA12.frx":0000
            FormatStyle(2)  =   "frmEMSSA12.frx":015C
            FormatStyle(3)  =   "frmEMSSA12.frx":020C
            FormatStyle(4)  =   "frmEMSSA12.frx":02C0
            FormatStyle(5)  =   "frmEMSSA12.frx":0398
            FormatStyle(6)  =   "frmEMSSA12.frx":0450
            FormatStyle(7)  =   "frmEMSSA12.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA12.frx":0550
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3400
         Index           =   1
         Left            =   120
         TabIndex        =   49
         Top             =   2640
         Width           =   11460
         Begin VB.Frame fraRequest 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้เบิก"
            Height          =   1395
            Left            =   180
            TabIndex        =   82
            Top             =   150
            Width           =   3500
            Begin EMS.SmartTextBox txtRequestPos 
               Height          =   315
               Left            =   945
               TabIndex        =   83
               TabStop         =   0   'False
               Top             =   615
               Width           =   2265
               _ExtentX        =   3995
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
            Begin EMS.SmartTextBox txtRequestDate 
               Height          =   315
               Left            =   945
               TabIndex        =   84
               TabStop         =   0   'False
               Top             =   990
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtRequestName 
               Height          =   315
               Left            =   210
               TabIndex        =   85
               TabStop         =   0   'False
               Top             =   240
               Width           =   3000
               _ExtentX        =   5292
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label lblRequestPos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   240
               TabIndex        =   87
               Top             =   615
               Width           =   600
            End
            Begin VB.Label lblRequestDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Left            =   540
               TabIndex        =   86
               Top             =   990
               Width           =   315
            End
         End
         Begin VB.Frame fraAppr 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้อนุมัติให้เบิก"
            Height          =   1395
            Left            =   210
            TabIndex        =   76
            Top             =   1860
            Width           =   3500
            Begin EMS.SmartTextBox txtApprPos 
               Height          =   315
               Left            =   945
               TabIndex        =   77
               TabStop         =   0   'False
               Top             =   615
               Width           =   2265
               _ExtentX        =   3995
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
            Begin EMS.SmartTextBox txtApprDate 
               Height          =   315
               Left            =   945
               TabIndex        =   78
               TabStop         =   0   'False
               Top             =   990
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtApprName 
               Height          =   315
               Left            =   210
               TabIndex        =   79
               TabStop         =   0   'False
               Top             =   240
               Width           =   3000
               _ExtentX        =   5292
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label lblApprDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Left            =   555
               TabIndex        =   81
               Top             =   990
               Width           =   315
            End
            Begin VB.Label lblApprPos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   270
               TabIndex        =   80
               Top             =   615
               Width           =   600
            End
         End
         Begin VB.CheckBox chkFlagApproval 
            BackColor       =   &H00E8EFE0&
            Caption         =   "อนุมัติให้เบิก"
            Height          =   255
            Left            =   1380
            TabIndex        =   75
            Top             =   1620
            Width           =   1215
         End
         Begin VB.Frame fraApprPay 
            BackColor       =   &H00E8EFE0&
            Caption         =   "จ่ายได้"
            Height          =   1395
            Left            =   3990
            TabIndex        =   69
            Top             =   150
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   0
               Left            =   2270
               Style           =   1  'Graphical
               TabIndex        =   70
               TabStop         =   0   'False
               Top             =   930
               Width           =   375
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   0
               Left            =   1245
               TabIndex        =   71
               Top             =   930
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboPayApprName 
               Height          =   315
               Left            =   240
               TabIndex        =   72
               Top             =   240
               Width           =   3000
               _ExtentX        =   5292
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
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Index           =   0
               Left            =   840
               TabIndex        =   74
               Top             =   930
               Width           =   315
            End
            Begin VB.Label lblApprPayName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หัวหน้าพัสดุ"
               Height          =   195
               Left            =   1335
               TabIndex        =   73
               Top             =   630
               Width           =   810
            End
         End
         Begin VB.Frame fraAccount 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ลงบัญชีพัสดุเมื่อ"
            Height          =   1215
            Left            =   7770
            TabIndex        =   64
            Top             =   150
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   2
               Left            =   1840
               Style           =   1  'Graphical
               TabIndex        =   65
               TabStop         =   0   'False
               Top             =   360
               Width           =   375
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   2
               Left            =   810
               TabIndex        =   66
               Top             =   360
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboAccountName 
               Height          =   315
               Left            =   810
               TabIndex        =   67
               Top             =   735
               Width           =   2610
               _ExtentX        =   4604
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
            Begin VB.Label lblAccountName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บัญชีพัสดุ"
               Height          =   195
               Left            =   105
               TabIndex        =   68
               Top             =   735
               Width           =   660
            End
         End
         Begin VB.Frame fraReceive 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รับของเมื่อ"
            Height          =   1785
            Left            =   7770
            TabIndex        =   55
            Top             =   1470
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   3
               Left            =   1840
               Style           =   1  'Graphical
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   240
               Width           =   375
            End
            Begin EMS.SmartTextBox txtReceiveDetail 
               Height          =   315
               Left            =   810
               TabIndex        =   57
               Top             =   615
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtReceivePos 
               Height          =   315
               Left            =   810
               TabIndex        =   58
               Top             =   1335
               Width           =   2570
               _ExtentX        =   4524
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
               Height          =   315
               Index           =   3
               Left            =   810
               TabIndex        =   59
               Top             =   240
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReceiveName 
               Height          =   315
               Left            =   810
               TabIndex        =   60
               Top             =   990
               Width           =   2610
               _ExtentX        =   4604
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
            Begin VB.Label lblReceiveName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้รับของ"
               Height          =   195
               Left            =   180
               TabIndex        =   63
               Top             =   990
               Width           =   555
            End
            Begin VB.Label lblReceiveDetail 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รายการ"
               Height          =   195
               Left            =   195
               TabIndex        =   62
               Top             =   615
               Width           =   540
            End
            Begin VB.Label lblReceivePos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   135
               TabIndex        =   61
               Top             =   1335
               Width           =   600
            End
         End
         Begin VB.Frame fraPay 
            BackColor       =   &H00E8EFE0&
            Caption         =   "จ่ายเมื่อ"
            Height          =   1395
            Left            =   3990
            TabIndex        =   50
            Top             =   1860
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   1
               Left            =   1810
               Style           =   1  'Graphical
               TabIndex        =   51
               TabStop         =   0   'False
               Top             =   360
               Width           =   375
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   1
               Left            =   780
               TabIndex        =   52
               Top             =   360
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboPayName 
               Height          =   315
               Left            =   780
               TabIndex        =   53
               Top             =   735
               Width           =   2610
               _ExtentX        =   4604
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
            Begin VB.Label lblPayName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "คลังพัสดุ"
               Height          =   195
               Left            =   120
               TabIndex        =   54
               Top             =   735
               Width           =   585
            End
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3405
         Index           =   2
         Left            =   120
         TabIndex        =   47
         Top             =   2640
         Width           =   11460
         Begin GridEX20.GridEX grdDataPay 
            Height          =   3015
            Left            =   120
            TabIndex        =   48
            Top             =   240
            Width           =   11190
            _ExtentX        =   19738
            _ExtentY        =   5318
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSA12.frx":0728
            FormatStyle(2)  =   "frmEMSSA12.frx":0884
            FormatStyle(3)  =   "frmEMSSA12.frx":0934
            FormatStyle(4)  =   "frmEMSSA12.frx":09E8
            FormatStyle(5)  =   "frmEMSSA12.frx":0AC0
            FormatStyle(6)  =   "frmEMSSA12.frx":0B78
            FormatStyle(7)  =   "frmEMSSA12.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA12.frx":0C78
         End
      End
      Begin VB.Label lblConsigneeDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6390
         TabIndex        =   89
         Top             =   660
         Width           =   885
      End
      Begin VB.Label lblSectionTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4740
         TabIndex        =   46
         Top             =   1410
         Width           =   180
      End
      Begin VB.Label lblF102Date 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4125
         TabIndex        =   45
         Top             =   660
         Width           =   795
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   555
         TabIndex        =   44
         Top             =   1770
         Width           =   675
      End
      Begin VB.Label lblSectionFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "จาก"
         Height          =   195
         Left            =   960
         TabIndex        =   43
         Top             =   1410
         Width           =   270
      End
      Begin VB.Label lblSectionName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         Height          =   195
         Left            =   540
         TabIndex        =   42
         Top             =   1035
         Width           =   690
      End
      Begin VB.Label lblF102No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบเบิกเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   390
         TabIndex        =   41
         Top             =   660
         Width           =   840
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8280
         TabIndex        =   22
         Top             =   2280
         Width           =   555
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   3075
      TabIndex        =   5
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9070
      TabIndex        =   2
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4405
      TabIndex        =   1
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdApprPay 
      Caption         =   "ยืนยันการจ่าย"
      Height          =   375
      Left            =   15
      TabIndex        =   0
      Top             =   6660
      Width           =   1500
   End
   Begin VB.CommandButton cmdCancelPay 
      Caption         =   "ยกเลิกการจ่าย"
      Height          =   375
      Left            =   1545
      TabIndex        =   6
      Top             =   6660
      Width           =   1500
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10400
      TabIndex        =   4
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10400
      TabIndex        =   3
      Top             =   6660
      Width           =   1300
   End
End
Attribute VB_Name = "frmEMSSA12"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA12"
Private Const SCREEN_ID = "EMSSA12"
Private Const TITLE_NAME = "การจ่ายพัสดุ"

Public Event UnloadForm()

Private Enum GCOL
   C_ORDER_NO
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_SHORT_NAME
   C_QUANTITY
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_MAKE_NAME
   C_COUNT
End Enum

Private Enum GCOL_P
   C_SEQUENCE
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_SHORT_NAME
   C_QUANTITY
   C_QUANTITY_STOCK
   C_QUANTITY_PURCHASE
   C_UNIT_PRICE
   C_TOTAL_PRICE
   C_PAY_DATE
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_COUNT
End Enum

Private Const CA_TAB_REQUEST As Integer = 0
Private Const CA_TAB_SIGN As Integer = 1
Private Const CA_TAB_PAY As Integer = 2

Private Const CA_PAY_APPR_DATE As Integer = 0
Private Const CA_PAY_DATE As Integer = 1
Private Const CA_ACCOUNT_DATE As Integer = 2
Private Const CA_RECEIVE_DATE As Integer = 3

Private Const CA_FLAG_REQUEST_FOR_PAY As Integer = 0
Private Const CA_FLAG_REQUEST_FOR_STOCK As Integer = 1

Private Const TAB_REQUEST_NAME As String = "รายการเบิกพัสดุ"
Private Const TAB_SIGN_NAME As String = "ข้อมูลการลงนาม"
Private Const TAB_PAY_NAME As String = "รายการจ่ายพัสดุ"

Private Const SVO_C As String = "C" ' สำหรับหน้าจัดทำ พ.1-02
Private Const SVO_P As String = "P" 'สำหรับหน้าจ่าย

Private Const SVO_APPROVE_N As String = "N" ' ยืนยันการจ่าย
Private Const SVO_APPROVE_E As String = "E" ' ยืนยันการจ่าย (ระบุจำนวน)

Private Const OPT_CHECK_REMAIN_YES = "Y" ' ตรวจสอบ
Private Const OPT_CHECK_REMAIN_NO = "N" ' ไม่ตรวจสอบ

Private Const OPT_FLAG_EDIT = "E"
Private Const OPT_FLAG_APPROVE = "A"
Private Const OPT_FLAG_CANCEL = "C"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mCArrayPay As CgrdArray
Private mCGridExPay As CGridEX

Private mMainMode As Enum_ScrMode

Private mF102ID As String
Private mStatus As String
Private mPurchaseDesc As String
Private mFlagPartialRec As String
Private mOptionFlag As String


'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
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
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitialGrid
   Call InitialGridPay
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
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


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdApprPay_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mOptionFlag = OPT_FLAG_APPROVE
   
   mMainMode = Edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   Call SetSmartTab(CA_TAB_SIGN)
   If mskDate(CA_PAY_DATE).Enabled And mskDate(CA_PAY_DATE).Visible Then
      mskDate(CA_PAY_DATE).SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprPay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelPay_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mOptionFlag = OPT_FLAG_CANCEL
   
   mskDate(CA_PAY_DATE).Text = gConstMskDate
   cboPayName.Text = ""
   
   mMainMode = Edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   Call SetSmartTab(CA_TAB_SIGN)
   If cboPayApprName.Enabled And cboPayApprName.Visible Then
      cboPayApprName.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelPay_Click")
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
   
   mOptionFlag = OPT_FLAG_EDIT
   
   mMainMode = Edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   Call SetSmartTab(CA_TAB_SIGN)
   If cboPayApprName.Enabled And cboPayApprName.Visible Then
      cboPayApprName.SetFocus
   End If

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'AUN Modified At 2012-03-29
   Dim i As Integer
   For i = 0 To 3
      If Not CheckValueDate(i) Then
        GoTo BEFORE_EXIT
      End If
   Next i
   'END AUN
   
   If Not ExecuteData Then
      GoTo BEFORE_EXIT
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mMainMode
      Case Edit
         Call ClearData(True)
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
   End Select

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
   
   RaiseEvent UnloadForm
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

Private Sub cmdF102No_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF102No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'AUN Modified At 2012-03-29
Private Function CheckValueDate(Index As Integer) As Boolean
On Error GoTo ErrHandle
    
    CheckValueDate = False
    
    Dim i As Integer
    Dim tmpIndex As Integer
    Dim Size As Integer
    
    Dim sCaption(0 To 6) As String
    sCaption(0) = lblDate(0).Caption 'วันที่ใบเบิก
    sCaption(1) = fraRequest.Caption 'ผู้เบิก
    sCaption(2) = fraAppr.Caption    'ผู้อนุมัติให้เบิก
    sCaption(3) = fraApprPay.Caption 'จ่ายได้
    sCaption(4) = fraPay.Caption     'จ่ายเมื่อ
    sCaption(5) = fraAccount.Caption 'ลงบัญชีพัสดุเมื่อ
    sCaption(6) = fraReceive.Caption 'รับของเมื่อ
    
    Dim sTxtDate(0 To 2) As String
    sTxtDate(0) = txtF102Date.Text
    sTxtDate(1) = txtRequestDate.Text
    sTxtDate(2) = txtApprDate.Text
    
    Size = UBound(sTxtDate)
    
    For i = Size To 0 Step -1
        If Len(sTxtDate(i)) > 0 Then 'Check ว่าเป็นค่าว่างหรือเปล่า
            If Not Validate_Date_FromTo(sTxtDate(i), mskDate(Index).Text, " " & sCaption(i) & " ", " " & sCaption(Index + 3) & " ") Then
                mskDate(Index).Text = gConstMskDate 'Set Default ให้เป็น __/__/____
                GoTo BEFORE_EXIT
            End If
        End If
    Next i
    
    CheckValueDate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckValueDate")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Function
'END AUN

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   Call CheckValueDate(Index) 'AUN Modified At 2012-03-29
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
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

Private Sub cboReceiveName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReceivePos.Text = cboReceiveName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReceiveName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReceivePos.Text = cboReceiveName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetSmartTab(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF102No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData(True)
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF102No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF102No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF102No.Text, lblF102No.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_REQUEST)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF102No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOfficeMatName.Text = ""
   txtOfficeMatCode.id = ""
   txtOfficeMatTypeCode.Text = ""
   txtOfficeMatTypeName.Text = ""
   txtMatMakeCode.Text = ""
   txtMatMakeName.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_KeyPress")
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

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 14, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_NAME", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGridPay()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridExPay = New CGridEX
   Set mCArrayPay = New CgrdArray

   Call Grid_Init_Default(grdDataPay, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายจากคลัง", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายโดยซื้อใหม่", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 18, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 12, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdDataPay, m_GXColumns, m_TotalWidth)
   Call mCArrayPay.init(GCOL_P.C_COUNT)
   Call mCGridExPay.InitObject(grdDataPay, mCArrayPay, , False)

   mCGridExPay.AutoSortColumn = False
   mCGridExPay.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGridPay")
   Err.Raise gErrhandler.LastErrNo, "InitialGridPay", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtCreateDatetime.alignment = vbCenter
   txtUpdateDatetime.alignment = vbCenter
   
   cboPayApprName.Clone = gCboOfficer
   cboPayApprName.LockLevel = cbsOffice
   
   cboAccountName.Clone = gCboOfficer
   cboAccountName.LockLevel = cbsOffice
   
   cboPayName.Clone = gCboOfficer
   cboPayName.LockLevel = cbsOffice
   
   cboReceiveName.Clone = gCboOfficer
   cboReceiveName.LockLevel = cbsOffice
   
   txtF102No.MaxLength = 20
   txtRequestPos.MaxLength = 100
   txtApprPos.MaxLength = 100
   txtReceiveDetail.MaxLength = 50
   txtReceivePos.MaxLength = 100
   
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
   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).TabIndex = Index
   Index = Index + 1
   optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).TabIndex = Index
   Index = Index + 1
   txtF102No.TabIndex = Index
   Index = Index + 1
   cmdF102No.TabIndex = Index
   Index = Index + 1
   txtF102Date.TabIndex = Index
   Index = Index + 1
   txtSectionName.TabIndex = Index
   Index = Index + 1
   txtSectionFrom.TabIndex = Index
   Index = Index + 1
   txtSectionTo.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
   Index = Index + 1
   SmartTab.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtOrderNo.TabIndex = Index
   Index = Index + 1
   txtOfficeMatTypeCode.TabIndex = Index
   Index = Index + 1
   txtOfficeMatTypeName.TabIndex = Index
   Index = Index + 1
   txtOfficeMatCode.TabIndex = Index
   Index = Index + 1
   txtOfficeMatName.TabIndex = Index
   Index = Index + 1
   txtQuantity.TabIndex = Index
   Index = Index + 1
   txtRequestName.TabIndex = Index
   Index = Index + 1
   txtRequestPos.TabIndex = Index
   Index = Index + 1
   txtRequestDate.TabIndex = Index
   Index = Index + 1
   cboPayApprName.TabIndex = Index
   Index = Index + 1
   mskDate(CA_PAY_APPR_DATE).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_PAY_APPR_DATE).TabIndex = Index
   Index = Index + 1
   mskDate(CA_ACCOUNT_DATE).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_ACCOUNT_DATE).TabIndex = Index
   Index = Index + 1
   cboAccountName.TabIndex = Index
   Index = Index + 1
   chkFlagApproval.TabIndex = Index
   Index = Index + 1
   txtApprName.TabIndex = Index
   Index = Index + 1
   txtApprPos.TabIndex = Index
   Index = Index + 1
   txtApprDate.TabIndex = Index
   Index = Index + 1
   mskDate(CA_PAY_DATE).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_PAY_DATE).TabIndex = Index
   Index = Index + 1
   cboPayName.TabIndex = Index
   Index = Index + 1
   mskDate(CA_RECEIVE_DATE).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_RECEIVE_DATE).TabIndex = Index
   Index = Index + 1
   txtReceiveDetail.TabIndex = Index
   Index = Index + 1
   cboReceiveName.TabIndex = Index
   Index = Index + 1
   txtReceivePos.TabIndex = Index
   Index = Index + 1
   grdDataPay.TabIndex = Index
   Index = Index + 1
   cmdApprPay.TabIndex = Index
   Index = Index + 1
   cmdCancelPay.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdApprPay.tag = "APPROVE_PAY"
   cmdCancelPay.tag = "CANCEL_PAY"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdF102No.tag = "SEARCH"
   
   Call InitForm_Style(Me)
   
   SmartTab.AddMenu TAB_REQUEST_NAME
   SmartTab.AddMenu TAB_SIGN_NAME
   SmartTab.AddMenu TAB_PAY_NAME
   SmartTab.ShowMenu
   Call SetSmartTab(CA_TAB_REQUEST)
   
   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True
   mStatus = ""
   lblStatus.Caption = ""

   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional ByVal pClearOption As Boolean = False)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
            If pClearOption Then
               If obj.Name <> txtF102No.Name Then
                  obj.Text = ""
                  obj.tag = ""
                  obj.id = ""
               End If
            Else
               obj.Text = ""
               obj.tag = ""
               obj.id = ""
            End If
      ElseIf TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = Unchecked
      End If
   Next
   
   mOptionFlag = ""
   
   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True
   mStatus = ""
   lblStatus.Caption = ""
   
   mCArray.Clear
   mCGridEx.Rebind
   mCArrayPay.Clear
   mCGridExPay.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle
   
   txtOrderNo.Text = ""
   txtOfficeMatTypeCode.Text = ""
   txtOfficeMatTypeCode.id = ""
   txtOfficeMatTypeName.Text = ""
   txtOfficeMatCode.Text = ""
   txtOfficeMatCode.id = ""
   txtOfficeMatName.Text = ""
   txtMatMakeCode.Text = ""
   txtMatMakeCode.id = ""
   txtMatMakeName.Text = ""
   txtQuantity.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtOrderNo.Text = mCArray(grdData.row, GCOL.C_ORDER_NO)
   txtOfficeMatCode.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_CODE)
   txtOfficeMatCode.id = mCArray(grdData.row, GCOL.C_OFFICE_MAT_ID)
   txtOfficeMatName.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_NAME)
   txtOfficeMatTypeCode.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_CODE)
   txtOfficeMatTypeCode.id = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_ID)
   txtOfficeMatTypeName.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_NAME)
   txtMatMakeCode.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_CODE)
   txtMatMakeCode.id = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_ID)
   txtMatMakeName.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_NAME)
   txtQuantity.Text = mCArray(grdData.row, GCOL.C_QUANTITY)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   LoadData = False
   
   If Not GetF102 Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetail
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ExecuteData() As Boolean
On Error GoTo ErrHandle
   
   ExecuteData = False
   
   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mOptionFlag
      Case OPT_FLAG_EDIT
         If Not UpdateF102 Then
            GoTo BEFORE_EXIT
         End If
      
      Case OPT_FLAG_APPROVE
         If Not ApprovePay Then
            GoTo BEFORE_EXIT
         End If
      
      Case OPT_FLAG_CANCEL
         If Not CancelPay Then
            GoTo BEFORE_EXIT
         End If
      
   End Select
   
   mOptionFlag = ""
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   ExecuteData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExecuteData")
   Err.Raise gErrhandler.LastErrNo, "ExecuteData", gErrhandler.LastErrMsg
End Function

Private Sub SearchClick()
On Error GoTo ErrHandle

   Dim frmSearch As frmEMSSA43
   
   Set frmSearch = New frmEMSSA43
   Load frmSearch
   frmSearch.Show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtF102No.Text = frmSearch.P_F102_NO
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_REQUEST)

BEFORE_EXIT:
   If Not frmSearch Is Nothing Then Unload frmSearch: Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub SetSmartTab(Index As Integer)
On Error GoTo ErrHandle
   
   SmartTab.Click_Tab (Index)
   
   Select Case Index
      Case CA_TAB_REQUEST
         fraTab(CA_TAB_REQUEST).Visible = True
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_PAY).Visible = False
      Case CA_TAB_SIGN
         fraTab(CA_TAB_REQUEST).Visible = False
         fraTab(CA_TAB_SIGN).Visible = True
         fraTab(CA_TAB_PAY).Visible = False
      Case CA_TAB_PAY
         fraTab(CA_TAB_REQUEST).Visible = False
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_PAY).Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSmartTab")
   Err.Raise gErrhandler.LastErrNo, "SetSmartTab", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   ' MAIN MODE
   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF102No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         cmdApprPay.Visible = False
         cmdCancelPay.Visible = False

         fraPay.ForeColor = CONST_TEXT_BLACK
         
         txtF102No.Locked = False
         grdData.Enabled = True
         grdDataPay.Enabled = True
         
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF102No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         fraPay.ForeColor = CONST_TEXT_BLACK
         
         txtF102No.Locked = False
         grdData.Enabled = True
         grdDataPay.Enabled = True
         
         cmdApprPay.Visible = True
         cmdCancelPay.Visible = True
         
         Select Case mStatus
            Case F102_STATUS_APPROVE
               If mFlagPartialRec = FLAG_N Then
                  cmdApprPay.Enabled = cBoolTag(cmdApprPay.tag)
                  cmdCancelPay.Enabled = False
               ElseIf mFlagPartialRec = FLAG_Y Then
                  cmdApprPay.Enabled = cBoolTag(cmdApprPay.tag)
                  cmdCancelPay.Enabled = cBoolTag(cmdCancelPay.tag)
               End If
               
            Case F102_STATUS_PROCUMENT
               If mFlagPartialRec = FLAG_N Then
                  cmdApprPay.Enabled = cBoolTag(cmdApprPay.tag)
                  cmdCancelPay.Enabled = False
               ElseIf mFlagPartialRec = FLAG_Y Then
                  cmdApprPay.Enabled = cBoolTag(cmdApprPay.tag)
                  cmdCancelPay.Enabled = cBoolTag(cmdCancelPay.tag)
               End If
                  
            Case F102_STATUS_CLOSE
               cmdApprPay.Enabled = False
               cmdCancelPay.Enabled = cBoolTag(cmdCancelPay.tag)
               
         End Select
         
      ' EDIT
      Case Edit
         Select Case mOptionFlag
            Case OPT_FLAG_EDIT
               cmdApprPay.Visible = False
               cmdCancelPay.Visible = False
               
               fraPay.ForeColor = CONST_TEXT_BLACK
               
               txtF102No.Locked = True
               cmdF102No.Enabled = False
               cboPayApprName.Enabled = True
               mskDate(CA_PAY_APPR_DATE).Enabled = True
               cmdDate(CA_PAY_APPR_DATE).Enabled = True
               mskDate(CA_ACCOUNT_DATE).Enabled = True
               cmdDate(CA_ACCOUNT_DATE).Enabled = True
               cboAccountName.Enabled = True
               mskDate(CA_RECEIVE_DATE).Enabled = True
               cmdDate(CA_RECEIVE_DATE).Enabled = True
               txtReceiveDetail.Locked = False
               cboReceiveName.Enabled = True
               txtReceivePos.Locked = False
               
            Case OPT_FLAG_APPROVE
               cmdApprPay.Visible = True
               cmdApprPay.Enabled = False
               cmdCancelPay.Visible = False
               cmdEdit.Visible = False
               
               fraPay.ForeColor = CONST_TEXT_BLUE
               
               txtF102No.Locked = True
               cmdF102No.Enabled = False
               cboPayApprName.Enabled = True
               mskDate(CA_PAY_APPR_DATE).Enabled = True
               cmdDate(CA_PAY_APPR_DATE).Enabled = True
               mskDate(CA_ACCOUNT_DATE).Enabled = True
               cmdDate(CA_ACCOUNT_DATE).Enabled = True
               cboAccountName.Enabled = True
               mskDate(CA_PAY_DATE).Enabled = True
               cmdDate(CA_PAY_DATE).Enabled = True
               cboPayName.Enabled = True
               mskDate(CA_RECEIVE_DATE).Enabled = True
               cmdDate(CA_RECEIVE_DATE).Enabled = True
               txtReceiveDetail.Locked = False
               cboReceiveName.Enabled = True
               txtReceivePos.Locked = False
               
            Case OPT_FLAG_CANCEL
               cmdApprPay.Visible = False
               cmdCancelPay.Visible = False
               cmdCancelPay.Enabled = False
               cmdEdit.Visible = False
               
               fraPay.ForeColor = CONST_TEXT_BLACK
               
               cboPayApprName.Enabled = True
               mskDate(CA_PAY_APPR_DATE).Enabled = True
               cmdDate(CA_PAY_APPR_DATE).Enabled = True
               mskDate(CA_ACCOUNT_DATE).Enabled = True
               cmdDate(CA_ACCOUNT_DATE).Enabled = True
               cboAccountName.Enabled = True
               mskDate(CA_RECEIVE_DATE).Enabled = True
               cmdDate(CA_RECEIVE_DATE).Enabled = True
               txtReceiveDetail.Locked = False
               cboReceiveName.Enabled = True
               txtReceivePos.Locked = False
               
         End Select
         
         grdDataPay.Enabled = True
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function DecodeFlagRequest(obj As OptionButton, value As String) As Boolean
On Error GoTo ErrHandle
   
   If obj.Index = CA_FLAG_REQUEST_FOR_PAY Then
      Select Case value
         Case FLAG_REQUEST_FOR_PAY
            DecodeFlagRequest = True
         Case FLAG_REQUEST_FOR_STOCK
            DecodeFlagRequest = False
      End Select
   ElseIf obj.Index = CA_FLAG_REQUEST_FOR_STOCK Then
      Select Case value
         Case FLAG_REQUEST_FOR_PAY
            DecodeFlagRequest = False
         Case FLAG_REQUEST_FOR_STOCK
            DecodeFlagRequest = True
      End Select
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeFlagRequest")
   Err.Raise gErrhandler.LastErrNo, "DecodeFlagRequest", gErrhandler.LastErrMsg
End Function

Private Function EncodeFlagRequest() As String
On Error GoTo ErrHandle
   
   If optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True Then
      EncodeFlagRequest = FLAG_REQUEST_FOR_PAY
   ElseIf optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).value = True Then
      EncodeFlagRequest = FLAG_REQUEST_FOR_STOCK
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeFlagRequest")
   Err.Raise gErrhandler.LastErrNo, "EncodeFlagRequest", gErrhandler.LastErrMsg
End Function

Private Function EncodeFlagApproval() As String
On Error GoTo ErrHandle
   
   Select Case chkFlagApproval.value
      Case Checked
         EncodeFlagApproval = FLAG_Y
      Case Unchecked
         EncodeFlagApproval = FLAG_N
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeFlagApproval")
   Err.Raise gErrhandler.LastErrNo, "EncodeFlagApproval", gErrhandler.LastErrMsg
End Function

Private Function DecodeFlagApproval(value As String) As OLE_TRISTATE
On Error GoTo ErrHandle
   
   Select Case value
      Case FLAG_Y
         DecodeFlagApproval = Checked
      Case FLAG_N
         DecodeFlagApproval = Unchecked
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeFlagApproval")
   Err.Raise gErrhandler.LastErrNo, "DecodeFlagApproval", gErrhandler.LastErrMsg
End Function

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim blnCheck As Boolean
   Dim clsValidate As clsValidateCboOfficer
   
   ValidateMainData = False
   
   'จ่ายได้
   If Not AccValidate_Lengh(cboPayApprName.Text, lblApprPayName.Caption, 1, 100, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboPayApprName.Enabled And cboPayApprName.Visible Then
         cboPayApprName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_PAY_APPR_DATE).Text, "วันที่จ่ายได้", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_PAY_APPR_DATE).Enabled And mskDate(CA_PAY_APPR_DATE).Visible Then
         mskDate(CA_PAY_APPR_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_PAY_APPR_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_PAY_APPR_DATE).Text, txtF102Date.Text, "วันที่จ่ายได้", "วันที่ใบเบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_PAY_APPR_DATE).Enabled And mskDate(CA_PAY_APPR_DATE).Visible Then
            mskDate(CA_PAY_APPR_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'จ่ายเมื่อ
   If mOptionFlag = OPT_FLAG_APPROVE Then
      If Not AccValidate_Date(mskDate(CA_PAY_DATE).Text, "วันที่จ่าย", True, True) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_PAY_DATE).Enabled And mskDate(CA_PAY_DATE).Visible Then
            mskDate(CA_PAY_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskDate(CA_PAY_DATE).Text, txtApprDate.Text, "วันที่จ่าย", "วันที่อนุมัติให้เบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_PAY_DATE).Enabled And mskDate(CA_PAY_DATE).Visible Then
            mskDate(CA_PAY_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Lengh(cboPayName.Text, lblPayName.Caption, 1, 100, True) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If cboPayName.Enabled And cboPayName.Visible Then
            cboPayName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ลงบัญชีพัสดุเมื่อ
   If Not AccValidate_Date(mskDate(CA_ACCOUNT_DATE).Text, "วันที่ลงบัญชีพัสดุ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_ACCOUNT_DATE).Enabled And mskDate(CA_ACCOUNT_DATE).Visible Then
         mskDate(CA_ACCOUNT_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_ACCOUNT_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_ACCOUNT_DATE).Text, txtF102Date.Text, "วันที่ลงบัญชีพัสดุ", "วันที่ใบเบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_ACCOUNT_DATE).Enabled And mskDate(CA_ACCOUNT_DATE).Visible Then
            mskDate(CA_ACCOUNT_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(cboAccountName.Text, lblAccountName.Caption, 1, 100, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboAccountName.Enabled And cboAccountName.Visible Then
         cboAccountName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'รับของเมื่อ
   If Not AccValidate_Date(mskDate(CA_RECEIVE_DATE).Text, "วันที่รับของ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_RECEIVE_DATE).Enabled And mskDate(CA_RECEIVE_DATE).Visible Then
         mskDate(CA_RECEIVE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_RECEIVE_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_RECEIVE_DATE).Text, txtF102Date.Text, "วันที่รับของ", "วันที่ใบเบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_RECEIVE_DATE).Enabled And mskDate(CA_RECEIVE_DATE).Visible Then
            mskDate(CA_RECEIVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mOptionFlag = OPT_FLAG_APPROVE Then
         If Not AccValidate_Date_Compare(mskDate(CA_RECEIVE_DATE).Text, mskDate(CA_PAY_DATE).Text, "วันที่รับของ", "วันที่จ่าย", DATECMP_LESSER) Then
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_SIGN)
            If mskDate(CA_RECEIVE_DATE).Enabled And mskDate(CA_RECEIVE_DATE).Visible Then
               mskDate(CA_RECEIVE_DATE).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not AccValidate_Lengh(txtReceiveDetail.Text, lblReceiveDetail.Caption, 1, 50, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtReceiveDetail.Enabled And txtReceiveDetail.Visible Then
         txtReceiveDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboReceiveName.Text)) <> 0 Or Len(Trim$(txtReceivePos.Text)) <> 0 Then
      blnCheck = True
   Else
      blnCheck = False
   End If
   
   If Not AccValidate_Lengh(cboReceiveName.Text, lblReceiveName.Caption, 1, 100, blnCheck) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboReceiveName.Enabled And cboReceiveName.Visible Then
         cboReceiveName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtReceivePos.Text, "ตำแหน่งผู้รับของ", 1, 100, blnCheck) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtReceivePos.Enabled And txtReceivePos.Visible Then
         txtReceivePos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   Set clsValidate = New clsValidateCboOfficer
   Call clsValidate.AddCombo(cboPayApprName)
   Call clsValidate.AddCombo(cboPayName)
   Call clsValidate.AddCombo(cboAccountName)
   Call clsValidate.AddCombo(cboReceiveName)
   If Not clsValidate.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function GetF102() As Boolean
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
   Dim lngRowCountP As Long
   Dim lngColCountP As Long
   Dim strDataP() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   Dim lngSequence As Long
   
   Dim strServiceOption As String
   Dim strOrgID As String
   Dim strF102No As String
   Dim flagCancelRec As String
   
   GetF102 = False
   
   strServiceName = "E10_GetF102"
   
   mCArray.Clear
   mCGridEx.Rebind
   Call ClearSubData
   mCArrayPay.Clear
   mCGridExPay.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_P
   strOrgID = gUser.Org_ID
   strF102No = txtF102No.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   txtF102No.Text = SASDGetValue(gSaSc, lngSout, "F102_NO")
   mF102ID = SASDGetValue(gSaSc, lngSout, "F102_ID")
   txtF102Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F102_DATE"))
   
   strTmp = SASDGetValue(gSaSc, lngSout, "FLAG_REQUEST")
   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = DecodeFlagRequest(optFlagRequest(CA_FLAG_REQUEST_FOR_PAY), strTmp)
   optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).value = DecodeFlagRequest(optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK), strTmp)
   
   txtConsigneeDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CONSIGNEE_DATE"))
   txtSectionName.Text = SASDGetValue(gSaSc, lngSout, "SECTION_NAME")
   txtSectionFrom.Text = SASDGetValue(gSaSc, lngSout, "SECTION_FROM")
   txtSectionTo.Text = SASDGetValue(gSaSc, lngSout, "SECTION_TO")
   txtRemark.Text = SASDGetValue(gSaSc, lngSout, "REMARK")
   
   mStatus = SASDGetValue(gSaSc, lngSout, "STATUS")
   mPurchaseDesc = SASDGetValue(gSaSc, lngSout, "PURCHASE_DESC")
   mFlagPartialRec = SASDGetValue(gSaSc, lngSout, "FLAG_PARTIAL_REC")
'''   lblStatus.Caption = "สถานะ - " & GetF102StatusDesc(mStatus, mPurchaseDesc, mFlagPartialRec)
   flagCancelRec = SASDGetValue(gSaSc, lngSout, "FLAG_CANCEL_REC")
   lblStatus.Caption = "สถานะ - " & GetF102StatusDesc(mStatus, mPurchaseDesc, mFlagPartialRec, flagCancelRec)
         
   txtRequestName.Text = SASDGetValue(gSaSc, lngSout, "REQUEST_NAME")
   txtRequestPos.Text = SASDGetValue(gSaSc, lngSout, "REQUEST_POS")
   txtRequestDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "REQUEST_DATE"))
   
   strTmp = SASDGetValue(gSaSc, lngSout, "FLAG_APPROVAL")
   chkFlagApproval.value = DecodeFlagApproval(strTmp)
   
   txtApprName.Text = SASDGetValue(gSaSc, lngSout, "APPR_NAME")
   txtApprPos.Text = SASDGetValue(gSaSc, lngSout, "APPR_POS")
   txtApprDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "APPR_DATE"))
   
   cboPayApprName.Text = SASDGetValue(gSaSc, lngSout, "PAY_APPR_NAME")
   mskDate(CA_PAY_APPR_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "PAY_APPR_DATE"), , True)
   
   mskDate(CA_PAY_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "PAY_DATE"), , True)
   cboPayName.Text = SASDGetValue(gSaSc, lngSout, "PAY_DESC")
   
   mskDate(CA_ACCOUNT_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "ACCOUNT_DATE"), , True)
   cboAccountName.Text = SASDGetValue(gSaSc, lngSout, "ACCOUNT_DESC")
   
   mskDate(CA_RECEIVE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE"), , True)
   txtReceiveDetail.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_DETAIL")
   cboReceiveName.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_NAME")
   txtReceivePos.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_POS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   
   'รายการเบิกพัสดุ
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_ORDER_NO, "ORDER_NO")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_ORDER_NO) = Format_Number(.GetValue(GCOL.C_ORDER_NO), 0, True)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
         strData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         strData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0, True)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   
   'รายการจ่ายพัสดุ
   lngRowCountP = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_P"))
   lngColCountP = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT_P"))
   
   ReDim strDataP(GCOL_P.C_COUNT) As String
   Set cls = New clsPipeData
   
   If lngRowCountP <> 0 Then
      With cls
         If Not .init(gSaSc, ColumnPipe, lngRowCountP, GCOL_P.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
               
         Call .SetValue(GCOL_P.C_OFFICE_MAT_ID, "OFFICE_MAT_ID_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME_P")
         Call .SetValue(GCOL_P.C_UNIT_ID, "UNIT_ID_P")
         Call .SetValue(GCOL_P.C_UNIT_CODE, "UNIT_CODE_P")
         Call .SetValue(GCOL_P.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME_P")
         Call .SetValue(GCOL_P.C_UNIT_NAME, "UNIT_NAME_P")
         Call .SetValue(GCOL_P.C_QUANTITY, "QUANTITY_P")
         Call .SetValue(GCOL_P.C_QUANTITY_STOCK, "QUANTITY_STOCK_P")
         Call .SetValue(GCOL_P.C_QUANTITY_PURCHASE, "QUANTITY_PURCHASE_P")
         Call .SetValue(GCOL_P.C_UNIT_PRICE, "UNIT_PRICE_P")
         Call .SetValue(GCOL_P.C_PAY_DATE, "PAY_DATE_P")
         
         lngSequence = 1
         strTmp = ""
         For i = 1 To lngRowCountP
            strDataP(GCOL_P.C_OFFICE_MAT_ID) = .GetValue(GCOL_P.C_OFFICE_MAT_ID)
            
            If strTmp <> strDataP(GCOL_P.C_OFFICE_MAT_ID) Then
               strDataP(GCOL_P.C_SEQUENCE) = i
               strDataP(GCOL_P.C_OFFICE_MAT_CODE) = .GetValue(GCOL_P.C_OFFICE_MAT_CODE)
               strDataP(GCOL_P.C_OFFICE_MAT_NAME) = .GetValue(GCOL_P.C_OFFICE_MAT_NAME)
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL_P.C_OFFICE_MAT_TYPE_ID)
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL_P.C_OFFICE_MAT_TYPE_CODE)
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL_P.C_OFFICE_MAT_TYPE_NAME)
               strDataP(GCOL_P.C_QUANTITY) = Format_Number(.GetValue(GCOL_P.C_QUANTITY), 0)
               strDataP(GCOL_P.C_UNIT_ID) = .GetValue(GCOL_P.C_UNIT_ID)
               strDataP(GCOL_P.C_UNIT_CODE) = .GetValue(GCOL_P.C_UNIT_CODE)
               strDataP(GCOL_P.C_UNIT_SHORT_NAME) = .GetValue(GCOL_P.C_UNIT_SHORT_NAME)
               strDataP(GCOL_P.C_UNIT_NAME) = .GetValue(GCOL_P.C_UNIT_NAME)
               
               lngSequence = lngSequence + 1
            Else
               strDataP(GCOL_P.C_SEQUENCE) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_CODE) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_NAME) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_ID) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_CODE) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_NAME) = ""
               strDataP(GCOL_P.C_QUANTITY) = ""
               strDataP(GCOL_P.C_UNIT_ID) = ""
               strDataP(GCOL_P.C_UNIT_CODE) = ""
               strDataP(GCOL_P.C_UNIT_SHORT_NAME) = ""
               strDataP(GCOL_P.C_UNIT_NAME) = ""
            End If
            strDataP(GCOL_P.C_QUANTITY_STOCK) = Format_Number(.GetValue(GCOL_P.C_QUANTITY_STOCK), 0)
            strDataP(GCOL_P.C_QUANTITY_PURCHASE) = Format_Number(.GetValue(GCOL_P.C_QUANTITY_PURCHASE), 0)
            strDataP(GCOL_P.C_UNIT_PRICE) = Format_Number(.GetValue(GCOL_P.C_UNIT_PRICE))
            strDataP(GCOL_P.C_PAY_DATE) = ThaiDate(.GetValue(GCOL_P.C_PAY_DATE))
            strDataP(GCOL_P.C_TOTAL_PRICE) = Format_Number(CDbl(strDataP(GCOL_P.C_QUANTITY_STOCK) + CDbl(strDataP(GCOL_P.C_QUANTITY_PURCHASE))) * CDbl(strDataP(GCOL_P.C_UNIT_PRICE)))
            
            strTmp = strDataP(GCOL_P.C_OFFICE_MAT_ID)
            
            If Not mCArrayPay.Add(strDataP) Then
               GoTo BEFORE_EXIT
            End If
         Next i
      End With
      
      mCGridExPay.Rebind
      
   End If
   
   GetF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF102")
   Err.Raise gErrhandler.LastErrNo, "GetF102", gErrhandler.LastErrMsg
End Function

Private Function UpdateF102() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   
   Dim strServiceOption As String
   Dim strF102ID As String
   Dim strOrgID As String
   Dim strF102No As String
   Dim strF102Date As String
   Dim strBudgetYear As String
   Dim strFlagRequest As String
   Dim strSectionName As String
   Dim strSectionFrom As String
   Dim strSectionTo As String
   Dim strRemark As String
   Dim strRequestName As String
   Dim strRequestPos As String
   Dim strRequestDate As String
   Dim strFlagApproval As String
   Dim strApprName As String
   Dim strApprPos As String
   Dim strApprDate As String
   Dim strPayApprName As String
   Dim strPayApprDate As String
   Dim strAccountDate As String
   Dim strAccountDesc As String
   Dim strReceiveDate As String
   Dim strReceiveDetail As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   
   Dim strRowCount As String
   Dim strOfficeMatID As String
   Dim strOrderNo As String
   Dim strUnitID As String
   Dim strQuantity As String
   
   UpdateF102 = False
   
   strServiceName = "E10_UpdF102"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_P
   strF102ID = mF102ID
   strOrgID = gUser.Org_ID
   strF102No = Trim$(txtF102No.Text)
   strF102Date = DateDMY2YMD(txtF102Date.Text)
   strBudgetYear = GetBudgetYear(txtF102Date.Text)
   strFlagRequest = EncodeFlagRequest
   strSectionName = Trim$(txtSectionName.Text)
   strSectionFrom = Trim$(txtSectionFrom.Text)
   strSectionTo = Trim$(txtSectionTo.Text)
   strRemark = Trim$(txtRemark.Text)
   strRequestName = Trim$(txtRequestName.Text)
   strRequestPos = Trim$(txtRequestPos.Text)
   strRequestDate = DateDMY2YMD(txtRequestDate.Text)
   strFlagApproval = EncodeFlagApproval
   strApprName = Trim$(txtApprName.Text)
   strApprPos = Trim$(txtApprPos.Text)
   strApprDate = DateDMY2YMD(txtApprDate.Text)
   strPayApprName = Trim$(cboPayApprName.Text)
   strPayApprDate = DateDMY2YMD(mskDate(CA_PAY_APPR_DATE).Text)
   strAccountDate = DateDMY2YMD(mskDate(CA_ACCOUNT_DATE).Text)
   strAccountDesc = Trim$(cboAccountName.Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   strReceiveDetail = Trim$(txtReceiveDetail.Text)
   strReceiveName = Trim$(cboReceiveName.Text)
   strReceivePos = Trim$(txtReceivePos.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", strF102ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_DATE", strF102Date) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_REQUEST", strFlagRequest) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_NAME", strSectionName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_FROM", strSectionFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_TO", strSectionTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_NAME", strRequestName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_POS", strRequestPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_DATE", strRequestDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_APPROVAL", strFlagApproval) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_NAME", strApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_POS", strApprPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", strApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_NAME", strPayApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_DATE", strPayApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DATE", strAccountDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DESC", strAccountDesc) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DETAIL", strReceiveDetail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      strOfficeMatID = mCArray(i, GCOL.C_OFFICE_MAT_ID)
      strOrderNo = Format_Number(mCArray(i, GCOL.C_ORDER_NO), 0, False)
      strUnitID = mCArray(i, GCOL.C_UNIT_ID)
      strQuantity = UnFormat_Number(mCArray(i, GCOL.C_QUANTITY), 0)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "ORDER_NO", strOrderNo, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", strUnitID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strRowCount = Trim$(str(mCArray.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF102")
   Err.Raise gErrhandler.LastErrNo, "UpdateF102", gErrhandler.LastErrMsg
End Function

Private Function ApprovePay() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strF102ID As String
   Dim strOrgID As String
   Dim strPayDate As String
   Dim strPayName As String
   Dim strPayApprName As String
   Dim strPayApprDate As String
   Dim strAccountName As String
   Dim strAccountDate As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   Dim strReceiveDetail As String
   Dim strReceiveDate As String
   Dim strCheckRemain As String
   
   Dim frmStockNotEnough As frmEMSSA51
   
   ApprovePay = False
   
   strServiceName = "E10_ApprovePay"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_APPROVE_N
   strF102ID = mF102ID
   strOrgID = gUser.Org_ID
   strPayDate = DateDMY2YMD(mskDate(CA_PAY_DATE).Text)
   strPayName = Trim$(cboPayName.Text)
   strPayApprName = Trim$(cboPayApprName.Text)
   strPayApprDate = DateDMY2YMD(mskDate(CA_PAY_APPR_DATE).Text)
   strAccountName = Trim$(cboAccountName.Text)
   strAccountDate = DateDMY2YMD(mskDate(CA_ACCOUNT_DATE).Text)
   strReceiveName = Trim$(cboReceiveName.Text)
   strReceivePos = Trim$(txtReceivePos.Text)
   strReceiveDetail = Trim$(txtReceiveDetail.Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   strCheckRemain = OPT_CHECK_REMAIN_YES
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", strF102ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_DATE", strPayDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_NAME", strPayName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_NAME", strPayApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_DATE", strPayApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_NAME", strAccountName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DATE", strAccountDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DETAIL", strReceiveDetail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CHECK_REMAIN", strCheckRemain) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If lngRetCode = RET_STOCK_NOT_ENOUGH Then
         Set frmStockNotEnough = New frmEMSSA51
         frmStockNotEnough.P_SOUT = lngSout
         frmStockNotEnough.P_F102_ID = strF102ID
         frmStockNotEnough.P_PAY_DATE = strPayDate
         frmStockNotEnough.P_PAY_NAME = strPayName
         frmStockNotEnough.P_PAY_APPR_NAME = strPayApprName
         frmStockNotEnough.P_PAY_APPR_DATE = strPayApprDate
         frmStockNotEnough.P_ACCOUNT_NAME = strAccountName
         frmStockNotEnough.P_ACCOUNT_DATE = strAccountDate
         frmStockNotEnough.P_RECEIVE_NAME = strReceiveName
         frmStockNotEnough.P_RECEIVE_POS = strReceivePos
         frmStockNotEnough.P_RECEIVE_DETAIL = strReceiveDetail
         frmStockNotEnough.P_RECEIVE_DATE = strReceiveDate
         Load frmStockNotEnough
         frmStockNotEnough.Show vbModal
         
         If Not frmStockNotEnough.P_SELECTED Then
            GoTo BEFORE_EXIT
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   ApprovePay = True
   
BEFORE_EXIT:
   If Not frmStockNotEnough Is Nothing Then Unload frmStockNotEnough: Set frmStockNotEnough = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprovePay")
   Err.Raise gErrhandler.LastErrNo, "ApprovePay", gErrhandler.LastErrMsg
End Function

Private Function CancelPay() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF102ID As String
   Dim strOrgID As String
   Dim strPayApprName As String
   Dim strPayApprDate As String
   Dim strAccountName As String
   Dim strAccountDate As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   Dim strReceiveDetail As String
   Dim strReceiveDate As String
   
   CancelPay = False
   
   strServiceName = "E10_CancelPay"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF102ID = mF102ID
   strOrgID = gUser.Org_ID
   strPayApprName = Trim$(cboPayApprName.Text)
   strPayApprDate = DateDMY2YMD(mskDate(CA_PAY_APPR_DATE).Text)
   strAccountName = Trim$(cboAccountName.Text)
   strAccountDate = DateDMY2YMD(mskDate(CA_ACCOUNT_DATE).Text)
   strReceiveName = Trim$(cboReceiveName.Text)
   strReceivePos = Trim$(txtReceivePos.Text)
   strReceiveDetail = Trim$(txtReceiveDetail.Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", strF102ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_NAME", strPayApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_DATE", strPayApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_NAME", strAccountName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DATE", strAccountDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DETAIL", strReceiveDetail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelPay = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelPay")
   Err.Raise gErrhandler.LastErrNo, "CancelPay", gErrhandler.LastErrMsg
End Function
