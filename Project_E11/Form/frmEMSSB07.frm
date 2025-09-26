VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB07 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7320
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7320
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1425
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   45
      TabIndex        =   1
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   30
      TabIndex        =   0
      Top             =   -90
      Width           =   11655
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการเสนอราคา"
         Height          =   4815
         Left            =   90
         TabIndex        =   19
         Top             =   1410
         Width           =   11475
         Begin GridEX20.GridEX grdData 
            Height          =   2820
            Left            =   60
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   240
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   4974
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
            FormatStyle(1)  =   "frmEMSSB07.frx":0000
            FormatStyle(2)  =   "frmEMSSB07.frx":015C
            FormatStyle(3)  =   "frmEMSSB07.frx":020C
            FormatStyle(4)  =   "frmEMSSB07.frx":02C0
            FormatStyle(5)  =   "frmEMSSB07.frx":0398
            FormatStyle(6)  =   "frmEMSSB07.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB07.frx":0530
         End
         Begin EMS.SmartTextBox txtOFFER_PRICE 
            Height          =   315
            Left            =   7500
            TabIndex        =   49
            Top             =   3510
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   10110
            TabIndex        =   47
            Top             =   3480
            Width           =   1230
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   1635
            Left            =   30
            TabIndex        =   29
            Top             =   3090
            Width           =   5415
            Begin EMS.SmartTextBox txtUnitName 
               Height          =   315
               Left            =   3660
               TabIndex        =   46
               TabStop         =   0   'False
               Top             =   1155
               Width           =   1665
               _ExtentX        =   2937
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtQuantity 
               Height          =   315
               Left            =   1680
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   1155
               Width           =   885
               _ExtentX        =   1561
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtEqTypeName 
               Height          =   315
               Left            =   2370
               TabIndex        =   44
               TabStop         =   0   'False
               Top             =   405
               Width           =   2955
               _ExtentX        =   5212
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtEqTypeCode 
               Height          =   315
               Left            =   1680
               TabIndex        =   43
               TabStop         =   0   'False
               Top             =   405
               Width           =   675
               _ExtentX        =   1191
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtOrderDetail 
               Height          =   315
               Left            =   1680
               TabIndex        =   42
               TabStop         =   0   'False
               Top             =   45
               Width           =   3645
               _ExtentX        =   6429
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtAssetEqTypeCode 
               Height          =   315
               Left            =   1680
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   780
               Width           =   675
               _ExtentX        =   1191
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtAssetEqTypeName 
               Height          =   315
               Left            =   2370
               TabIndex        =   57
               TabStop         =   0   'False
               Top             =   780
               Width           =   2955
               _ExtentX        =   5212
               _ExtentY        =   556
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
            Begin VB.Label lblOffEqType 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   105
               TabIndex        =   59
               Top             =   420
               Width           =   1500
            End
            Begin VB.Label lblAsset 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสครุภัณฑ์สำนักงาน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   58
               Top             =   780
               Width           =   1500
            End
            Begin VB.Label lblQuantity 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1095
               TabIndex        =   41
               Top             =   1125
               Width           =   510
            End
            Begin VB.Label lblEq 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   300
               TabIndex        =   40
               Top             =   420
               Width           =   1305
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "รายการสิ่งของ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   240
               TabIndex        =   39
               Top             =   45
               Width           =   1365
            End
            Begin VB.Label lblUnitName 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2910
               TabIndex        =   38
               Top             =   1155
               Width           =   645
            End
         End
         Begin EMS.SmartTextBox txtTOTAL_COL_OFFER_PRICE 
            Height          =   315
            Left            =   7500
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   3135
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   24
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
         Begin EMS.SmartTextBox txtTOTAL_COL_NEGO_PRICE 
            Height          =   315
            Left            =   9960
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   3135
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   24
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
         Begin EMS.SmartTextBox txtTOTAL_OFFER_PRICE 
            Height          =   315
            Left            =   8670
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   3510
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   24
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
         Begin EMS.SmartTextBox txtNEGO_PRICE_1 
            Height          =   315
            Left            =   7500
            TabIndex        =   50
            Top             =   3870
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtNEGO_PRICE_2 
            Height          =   315
            Left            =   7500
            TabIndex        =   51
            Top             =   4230
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtTOTAL_NEGO_PRICE_1 
            Height          =   315
            Left            =   8670
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   3870
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   24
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
         Begin EMS.SmartTextBox txtTOTAL_NEGO_PRICE_2 
            Height          =   315
            Left            =   8670
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   4230
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   24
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
         Begin VB.Label lblQutPrice 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาเสนอ หน่วยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5490
            TabIndex        =   60
            Top             =   3510
            Width           =   1935
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อรองครั้งที่ 2 หน่วยละ"
            Height          =   195
            Left            =   5430
            TabIndex        =   55
            Top             =   4230
            Width           =   1995
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อรอง หน่วยละ"
            Height          =   195
            Left            =   5580
            TabIndex        =   54
            Top             =   3870
            Width           =   1845
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อรอง"
            Height          =   195
            Left            =   8940
            TabIndex        =   22
            Top             =   3135
            Width           =   915
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาเสนอ"
            Height          =   195
            Left            =   6330
            TabIndex        =   21
            Top             =   3135
            Width           =   1095
         End
      End
      Begin EMS.SmartTextBox txtUpdate_Datetime 
         Height          =   315
         Left            =   9720
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   6360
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
      Begin EMS.SmartTextBox txtUpdate_User 
         Height          =   315
         Left            =   6435
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   6360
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
      Begin EMS.SmartTextBox txtCreate_Datetime 
         Height          =   315
         Left            =   3750
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   6360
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
      Begin EMS.SmartTextBox txtCreate_User 
         Height          =   315
         Left            =   690
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   6360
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
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Index           =   0
         Left            =   4470
         TabIndex        =   12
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
      Begin EMS.SmartTextBox txtF122_no 
         Height          =   315
         Left            =   1530
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   300
         Width           =   2100
         _ExtentX        =   3704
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
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Index           =   1
         Left            =   6585
         TabIndex        =   14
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
      Begin EMS.SmartTextBox txtSuppiler_name 
         Height          =   315
         Left            =   2025
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1020
         Width           =   5535
         _ExtentX        =   9763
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
      Begin EMS.SmartTextBox txtRef_101 
         Height          =   315
         Left            =   9060
         TabIndex        =   25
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
         Left            =   1530
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   660
         Width           =   6030
         _ExtentX        =   10636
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
      Begin EMS.SmartTextBox txtSuppiler_no 
         Height          =   315
         Left            =   1530
         TabIndex        =   30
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
      Begin EMS.SmartTextBox txtVAT 
         Height          =   315
         Left            =   11100
         TabIndex        =   31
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
      Begin MSMask.MaskEdBox mskBid_Time 
         Height          =   300
         Left            =   9060
         TabIndex        =   35
         Top             =   315
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14737632
         Enabled         =   0   'False
         MaxLength       =   5
         Mask            =   "##.##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtVAT_TYPE 
         Height          =   315
         Left            =   9060
         TabIndex        =   37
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   11445
         TabIndex        =   36
         Top             =   1080
         Width           =   120
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทภาษี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8115
         TabIndex        =   32
         Top             =   1080
         Width           =   870
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   480
         TabIndex        =   28
         Top             =   690
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิง พ.1-01 เลขที่ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7650
         TabIndex        =   26
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เสนอราคา"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   24
         Top             =   1050
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประกาศสอบราคาที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   18
         Top             =   330
         Width           =   1365
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3795
         TabIndex        =   17
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เปิดซองวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5550
         TabIndex        =   16
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เวลา"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8655
         TabIndex        =   15
         Top             =   345
         Width           =   315
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5640
         TabIndex        =   11
         Top             =   6420
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8730
         TabIndex        =   10
         Top             =   6420
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2985
         TabIndex        =   9
         Top             =   6420
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   165
         TabIndex        =   8
         Top             =   6420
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
Attribute VB_Name = "frmEMSSB07"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB07"
Private Const FORM_TITLE = "รายละเอียดการเสนอราคา"
Private Const SCREEN_ID = "EMSSB07"
Private mSCREEN_NO As String

Private f122_service As clsF122_DAO
Private f122_data As clsF122_DTO

Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mParentForm As Form

Private f122_r_row As Integer

Private blnCommit As Boolean
Private blnNoArrear As Boolean
Private blnDataSave As Boolean
Private blnDataChange As Boolean
Private blnFromEditPrice As Boolean

Private Enum GRID_DATA
   COL_F101_D_ID = 0
   COL_F122_ORDER_NO
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL_GRID
   COL_OFFER_PRICE
   COL_TOT_OFFER_PRICE
   COL_NEGO_PRICE
   COL_TOT_NEGO_PRICE
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_NEGO_PRICE_1
   COL_TOT_NEGO_PRICE_1
   COL_NEGO_PRICE_2
   COL_TOT_NEGO_PRICE_2
   COL_COUNT
End Enum

Private Enum GRID_DATA_E
   COL_EQ_TYPE_CODE = GRID_DATA.COL_COUNT
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Private Enum GRID_DATA_P
   COL_OFF_EQ_TYPE_CODE = GRID_DATA.COL_COUNT
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   GRID_SELECT
End Enum

Private Enum UPDATE_F122D
   COL_F101_D_ID = 0
   COL_OFFER_PRICE
   COL_NEGO_PRICE_1
   COL_NEGO_PRICE_2
   COL_QUANTITY
   COL_COUNT
End Enum

Public Property Let SET_PARENT_FORM(ByVal val As Form)
   Set mParentForm = val
End Property

Public Property Get GET_SAVE() As Boolean
   GET_SAVE = blnCommit
End Property

Public Property Get GET_NO_ARREAR() As Boolean
   GET_NO_ARREAR = blnNoArrear
End Property

Public Property Get GET_F122_R_ROW() As Integer
   GET_F122_R_ROW = f122_r_row
End Property

Public Property Let SET_F122_R_ROW(ByVal val As Integer)
   f122_r_row = val
End Property

Public Property Get GET_BLN_EDIT_PRICE() As Boolean
   GET_BLN_EDIT_PRICE = blnFromEditPrice
End Property

Public Property Let SET_BLN_EDIT_PRICE(ByVal val As Boolean)
   blnFromEditPrice = val
End Property

Public Property Get GET_F122_DATA() As clsF122_DTO
   Set GET_F122_DATA = f122_data
End Property

Public Property Let SET_F122_DATA(ByVal val As clsF122_DTO)
   Set f122_data = val
End Property

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   Call InitForm_Style(Me, True, True, True)
   Call LoadControl
   Call initGrid
   Call SetUI
   Call SetEnableUI
   Call CalculateTotal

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

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงรายการ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ หน่วยละ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ (รวม)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อรองแล้ว", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อรองแล้ว(รวม)", 3, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   End If
   
   If gCurrAppPartType = gAppType.App_Part_Type_P Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   End If

   m_TotalWidth = 18

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         Call mCArray.init(GRID_DATA_E.COL_COUNT)
      
      Case gAppType.App_Part_Type_P
         Call mCArray.init(GRID_DATA_P.COL_COUNT)
      
      Case gAppType.App_Part_Type_S
         Call mCArray.init(GRID_DATA.COL_COUNT)
   End Select

   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim tabIndex As Integer
   Dim txtPos As Double
   
   Set f122_service = New clsF122_DAO
   'Set f122_data = New clsF122_DTO
   
   Set mCArray = New CgrdArray
   Set mCGridEX = New CGridEX
   
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1

   txtOFFER_PRICE.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtNEGO_PRICE_1.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtNEGO_PRICE_2.tabIndex = tabIndex: tabIndex = tabIndex + 1

   cmdEdit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSave.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdCancel.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1

   grdData.TabStop = True

   txtOFFER_PRICE.TabStop = True
   txtNEGO_PRICE_1.TabStop = True
   txtNEGO_PRICE_2.TabStop = True

   cmdEdit.TabStop = True
   cmdSave.TabStop = True
   cmdCancel.TabStop = True
   cmdExit.TabStop = True

   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         txtPos = txtAssetEqTypeCode.Top
         lblAsset.Visible = False
         lblOffEqType.Visible = False
         txtAssetEqTypeCode.Visible = False
         txtAssetEqTypeName.Visible = False
         lblQuantity.Top = txtPos
         txtQuantity.Top = txtPos
         lblUnitName.Top = txtPos
         txtUnitName.Top = txtPos

      Case gAppType.App_Part_Type_P
         lblEq.Visible = False
         
      Case gAppType.App_Part_Type_S
         txtPos = txtAssetEqTypeCode.Top
         lblEq.Visible = False
         lblAsset.Visible = False
         lblOffEqType.Visible = False
         txtEqTypeCode.Visible = False
         txtEqTypeName.Visible = False
         txtAssetEqTypeCode.Visible = False
         txtAssetEqTypeName.Visible = False
         lblQuantity.Top = txtPos
         txtQuantity.Top = txtPos
         lblUnitName.Top = txtPos
         txtUnitName.Top = txtPos
         
         txtOrderDetail.Multiline = True
         txtOrderDetail.Height = 690
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub EditRowData()
On Error GoTo ErrHandle

   Dim rowSelect As Integer
   
   Dim blnNego1IsZero As Boolean
   Dim blnNego2IsZero As Boolean

   Dim negoPrice As String
   Dim totNegoPrice As String
   
   rowSelect = grdData.row
   
   If val(txtNEGO_PRICE_1.Text) = 0 Then blnNego1IsZero = True
   If val(txtNEGO_PRICE_2.Text) = 0 Then blnNego2IsZero = True

   If blnNego1IsZero And blnNego2IsZero Then
      negoPrice = txtOFFER_PRICE.Text
      totNegoPrice = txtTOTAL_OFFER_PRICE.Text
   ElseIf Not blnNego1IsZero And blnNego2IsZero Then
      negoPrice = txtNEGO_PRICE_1.Text
      totNegoPrice = txtTOTAL_NEGO_PRICE_1.Text
   ElseIf Not blnNego2IsZero Then
      negoPrice = txtNEGO_PRICE_2.Text
      totNegoPrice = txtTOTAL_NEGO_PRICE_2.Text
   End If

   mCArray.data(rowSelect, GRID_DATA.COL_OFFER_PRICE) = txtOFFER_PRICE.Text
   mCArray.data(rowSelect, GRID_DATA.COL_TOT_OFFER_PRICE) = txtTOTAL_OFFER_PRICE.Text
   mCArray.data(rowSelect, GRID_DATA.COL_NEGO_PRICE) = negoPrice
   mCArray.data(rowSelect, GRID_DATA.COL_TOT_NEGO_PRICE) = totNegoPrice
   mCArray.data(rowSelect, GRID_DATA.COL_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
   mCArray.data(rowSelect, GRID_DATA.COL_TOT_NEGO_PRICE_1) = txtTOTAL_NEGO_PRICE_1.Text
   mCArray.data(rowSelect, GRID_DATA.COL_NEGO_PRICE_2) = txtNEGO_PRICE_2.Text
   mCArray.data(rowSelect, GRID_DATA.COL_TOT_NEGO_PRICE_2) = txtTOTAL_NEGO_PRICE_2.Text

   Call mCGridEX.RefreshRowIndex(rowSelect)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditRowData")
   Err.Raise gErrhandler.LastErrNo, "EditRowData", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotal()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim sumTotOffer As Double
   Dim sumTotNego As Double

   For i = 1 To mCArray.ItemCount
      sumTotOffer = sumTotOffer + val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_OFFER_PRICE)))
      sumTotNego = sumTotNego + val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_NEGO_PRICE)))
   Next

   txtTOTAL_COL_OFFER_PRICE.Text = Format_Number(sumTotOffer)
   txtTOTAL_COL_NEGO_PRICE.Text = Format_Number(sumTotNego)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pdata(UPDATE_F122D.COL_COUNT) As String

   f122_data.SET_REC_COUNT = mCArray.ItemCount

   For i = 1 To mCArray.ItemCount
      pdata(UPDATE_F122D.COL_F101_D_ID) = pdata(UPDATE_F122D.COL_F101_D_ID) & _
      mCArray.data(i, GRID_DATA.COL_F101_D_ID) & "|"

      pdata(UPDATE_F122D.COL_OFFER_PRICE) = pdata(UPDATE_F122D.COL_OFFER_PRICE) & _
      Format_Number(mCArray.data(i, GRID_DATA.COL_OFFER_PRICE), , False) & "|"

      pdata(UPDATE_F122D.COL_NEGO_PRICE_1) = pdata(UPDATE_F122D.COL_NEGO_PRICE_1) & _
      Format_Number(mCArray.data(i, GRID_DATA.COL_NEGO_PRICE_1), , False) & "|"

      pdata(UPDATE_F122D.COL_NEGO_PRICE_2) = pdata(UPDATE_F122D.COL_NEGO_PRICE_2) & _
      Format_Number(mCArray.data(i, GRID_DATA.COL_NEGO_PRICE_2), , False) & "|"

      pdata(UPDATE_F122D.COL_QUANTITY) = pdata(UPDATE_F122D.COL_QUANTITY) & _
      Format_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY), 0, False) & "|"
   Next

   f122_data.SET_F101_D_ID = pdata(UPDATE_F122D.COL_F101_D_ID)
   f122_data.SET_OFFER_PRICE = pdata(UPDATE_F122D.COL_OFFER_PRICE)
   f122_data.SET_NEGO_PRICE_1 = pdata(UPDATE_F122D.COL_NEGO_PRICE_1)
   f122_data.SET_NEGO_PRICE_2 = pdata(UPDATE_F122D.COL_NEGO_PRICE_2)
   f122_data.SET_QUANTITY = pdata(UPDATE_F122D.COL_QUANTITY)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal typeUI As TYPE_UI = ALL)
On Error GoTo ErrHandle

   If f122_data Is Nothing Then GoTo BEFORE_EXIT

   Dim i As Integer
   Dim colNego As Integer
   Dim colTotNego As Integer
   
   Dim pdata() As String
   Dim tmpData() As String

   Select Case typeUI
      Case ALL
         txtF122_no.Text = f122_data.GET_F122_NO
         txtDate.Item(0).Text = ThaiDate(f122_data.GET_F122_DATE)
         txtDate.Item(1).Text = ThaiDate(f122_data.GET_BID_DATE)
         mskBid_Time.Text = IIf(f122_data.GET_BID_TIME <> "", f122_data.GET_BID_TIME, gConstMskTime)
         txtRemark.Text = f122_data.GET_REMARK
         txtRef_101.Text = f122_data.GET_F101_NO
         txtSuppiler_no.Text = f122_data.GET_SUPPLIER_CODE
         txtSuppiler_name.Text = f122_data.GET_SUPPLIER_NAME
         txtVAT_TYPE.Text = f122_data.GET_VAT_TYPE
         txtVat.Text = f122_data.GET_VAT_RATE

         mCArray.Clear
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               ReDim pdata(GRID_DATA_E.COL_COUNT) As String
               
            Case gAppType.App_Part_Type_P
               ReDim pdata(GRID_DATA_P.COL_COUNT) As String
               
            Case gAppType.App_Part_Type_S
               ReDim pdata(GRID_DATA.COL_COUNT) As String
         End Select
         
         For i = 1 To f122_data.GET_F122_ARRAY_D.ItemCount
            If Not f122_data.GetRowDataDetail(1, tmpData, i) Then GoTo BEFORE_EXIT

            pdata(GRID_DATA.COL_F122_ORDER_NO) = tmpData(LST_F122D.COL_F122_ORDER_NO)
            pdata(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(LST_F122D.COL_QUANTITY), 0)
            pdata(GRID_DATA.COL_ORDER_DETAIL) = tmpData(LST_F122D.COL_ORDER_DETAIL)
            
            pdata(GRID_DATA.COL_OFFER_PRICE) = Format_Number(tmpData(LST_F122D.COL_OFFER_PRICE))
            pdata(GRID_DATA.COL_TOT_OFFER_PRICE) = Format_Number(tmpData(LST_F122D.COL_TOT_OFFER_PRICE))
            
            pdata(GRID_DATA.COL_NEGO_PRICE) = Format_Number(tmpData(LST_F122D.COL_NEGO_PRICE))
            pdata(GRID_DATA.COL_TOT_NEGO_PRICE) = Format_Number(tmpData(LST_F122D.COL_TOT_NEGO_PRICE))
            
            pdata(GRID_DATA.COL_NEGO_PRICE_1) = Format_Number(tmpData(LST_F122D.COL_NEGO_PRICE_1))
            pdata(GRID_DATA.COL_TOT_NEGO_PRICE_1) = Format_Number(tmpData(LST_F122D.COL_TOT_NEGO_PRICE_1))
            pdata(GRID_DATA.COL_NEGO_PRICE_2) = Format_Number(tmpData(LST_F122D.COL_NEGO_PRICE_2))
            pdata(GRID_DATA.COL_TOT_NEGO_PRICE_2) = Format_Number(tmpData(LST_F122D.COL_TOT_NEGO_PRICE_2))
            
            Select Case gCurrAppPartType
               Case gAppType.App_Part_Type_E
                  pdata(GRID_DATA.COL_F101_D_ID) = tmpData(LST_F122D_E.COL_F101_D_ID)
                  pdata(GRID_DATA.COL_UNIT_ID) = tmpData(LST_F122D_E.COL_UNIT_ID)
                  pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_F122D_E.COL_UNIT_NAME)
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(LST_F122D.COL_ORDER_DETAIL) <> "", _
                                                               tmpData(LST_F122D.COL_ORDER_DETAIL), _
                                                               tmpData(LST_F122D_E.COL_EQ_TYPE_NAME))
                  pdata(GRID_DATA_E.COL_EQ_TYPE_CODE) = tmpData(LST_F122D_E.COL_EQ_TYPE_CODE)
                  pdata(GRID_DATA_E.COL_EQ_TYPE_NAME) = tmpData(LST_F122D_E.COL_EQ_TYPE_NAME)
               
               Case gAppType.App_Part_Type_P
                  pdata(GRID_DATA.COL_F101_D_ID) = tmpData(LST_F122D_P.COL_F101_P_ID)
                  pdata(GRID_DATA.COL_UNIT_ID) = tmpData(LST_F122D_P.COL_UNIT_ID)
                  pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_F122D_P.COL_UNIT_NAME)
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(LST_F122D.COL_ORDER_DETAIL) <> "", _
                                                               tmpData(LST_F122D.COL_ORDER_DETAIL), _
                                                               tmpData(LST_F122D_P.COL_ASSET_OFF_EQ_NAME))
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = tmpData(LST_F122D_P.COL_OFF_EQ_TYPE_CODE)
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = tmpData(LST_F122D_P.COL_OFF_EQ_TYPE_NAME)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = tmpData(LST_F122D_P.COL_ASSET_OFF_EQ_ID)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = tmpData(LST_F122D_P.COL_ASSET_OFF_EQ_CODE)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = tmpData(LST_F122D_P.COL_ASSET_OFF_EQ_NAME)
            
               Case gAppType.App_Part_Type_S
                  pdata(GRID_DATA.COL_F101_D_ID) = tmpData(LST_F122D_S.COL_F101_S_ID)
                  pdata(GRID_DATA.COL_UNIT_ID) = ""
                  pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_F122D_S.COL_UNIT)
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = tmpData(LST_F122D.COL_ORDER_DETAIL)
            End Select

            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next

         mCGridEX.Rebind

         txtCreate_User.Text = f122_data.GET_CREATE_USER
         txtCreate_Datetime.Text = ThaiDate(f122_data.GET_CREATE_DATETIME)
         txtUpdate_User.Text = f122_data.GET_UPDATE_USER
         txtUpdate_Datetime.Text = ThaiDate(f122_data.GET_UPDATE_DATETIME)

         Call SetUI(GRID_SELECT)

      Case GRID_SELECT
         Dim rowSelect As Integer
         rowSelect = grdData.row

         If rowSelect = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

         txtOFFER_PRICE.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_OFFER_PRICE), , , True)
         txtNEGO_PRICE_1.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_NEGO_PRICE_1), , , True)
         txtNEGO_PRICE_2.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_NEGO_PRICE_2), , , True)
         txtTOTAL_OFFER_PRICE.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_TOT_OFFER_PRICE), , , True)
         txtTOTAL_NEGO_PRICE_1.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_TOT_NEGO_PRICE_1), , , True)
         txtTOTAL_NEGO_PRICE_2.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_TOT_NEGO_PRICE_2), , , True)

         txtOrderDetail.Text = mCArray.data(rowSelect, GRID_DATA.COL_ORDER_DETAIL)
         txtQuantity.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_QUANTITY), 0, , True)
         txtUnitName.Text = mCArray.data(rowSelect, GRID_DATA.COL_UNIT_NAME)

         If gCurrAppPartType = gAppType.App_Part_Type_E Then
            txtEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_CODE)
            txtEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_NAME)

         ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
            txtEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_CODE)
            txtEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_NAME)
            txtAssetEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_CODE)
            txtAssetEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_NAME)
         End If
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub CheckFlagArrear()
On Error GoTo ErrHandle

   Dim i As Integer
   
   blnNoArrear = True

   For i = 1 To mCArray.ItemCount
      If val(mCArray.data(i, GRID_DATA.COL_OFFER_PRICE)) = 0 And _
         val(mCArray.data(i, GRID_DATA.COL_NEGO_PRICE_1)) = 0 And _
         val(mCArray.data(i, GRID_DATA.COL_NEGO_PRICE_2)) = 0 Then
         blnNoArrear = False
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFlagArrear")
   Err.Raise gErrhandler.LastErrNo, "SetFlagArrear", gErrhandler.LastErrMsg
End Sub

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle

   ValidateDetail = False
   
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim rowSelect As Integer
   
   If Not AccValidate_Number(txtOFFER_PRICE.Text, lblQutPrice.Caption, True, False) Then
      mLock.UnlockUI
      If txtOFFER_PRICE.Enabled And txtOFFER_PRICE.Visible Then
         txtOFFER_PRICE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   rowSelect = grdData.row

   If Format_Number(txtOFFER_PRICE.Text) <> _
      Format_Number(f122_data.GET_F122_ARRAY_D.data(rowSelect, LST_F122D.COL_OFFER_PRICE)) Or _
      Format_Number(txtNEGO_PRICE_1.Text) <> _
      Format_Number(f122_data.GET_F122_ARRAY_D.data(rowSelect, LST_F122D.COL_NEGO_PRICE_1)) Or _
      Format_Number(txtNEGO_PRICE_2.Text) <> _
      Format_Number(f122_data.GET_F122_ARRAY_D.data(rowSelect, LST_F122D.COL_NEGO_PRICE_2)) Then
      blnDataChange = True
      blnDataSave = False
   Else
      blnDataChange = False
   End If

   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function Validate() As Boolean
On Error GoTo ErrHandle

   Validate = False

   Dim i As Integer
   Dim haveNoArrear As Boolean

   haveNoArrear = True

   For i = 1 To mCArray.ItemCount
      If val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_OFFER_PRICE))) = 0 And _
         val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_NEGO_PRICE_1))) = 0 And _
         val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_NEGO_PRICE_2))) = 0 Then
         haveNoArrear = False
      End If
   Next

   If Not haveNoArrear Then
      If MsgBox("มีรายการที่ยังไม่ได้ระบุราคาเสนอ ต้องการยืนยันการแก้ไขราคาหรือไม่", _
                 vbYesNo + vbQuestion + vbDefaultButton2, _
                 MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   End If

   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Sub ExitForm()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   
   If Not mParentForm Is Nothing Then
      mParentForm.Show
   End If
   
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExitForm")
   Err.Raise gErrhandler.LastErrNo, "ExitForm", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableUI()
On Error GoTo ErrHandle

   txtOFFER_PRICE.Enabled = blnFromEditPrice
   txtNEGO_PRICE_1.Enabled = blnFromEditPrice
   txtNEGO_PRICE_2.Enabled = blnFromEditPrice

   cmdEdit.Enabled = blnFromEditPrice

   cmdSave.Enabled = False
   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableUI")
   Err.Raise gErrhandler.LastErrNo, "SetEnableUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   Call EditRowData
   Call CalculateTotal

   cmdSave.Enabled = True
   cmdCancel.Enabled = True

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate Then GoTo BEFORE_EXIT

   Call GetUI

   If Not f122_service.UpdF122D(f122_data) Then GoTo BEFORE_EXIT

   f122_data.SET_TOT_AMT_OFFER = UnFormat_Number(txtTOTAL_COL_OFFER_PRICE.Text)
   f122_data.SET_TOT_AMT_NEGO = UnFormat_Number(txtTOTAL_COL_NEGO_PRICE.Text)

   blnCommit = True
   blnDataSave = True

   cmdSave.Enabled = False
   cmdCancel.Enabled = False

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

   If Not f122_service.LstF122D(f122_data) Then GoTo BEFORE_EXIT
   Call SetUI
   Call CalculateTotal

   blnDataChange = False

   cmdSave.Enabled = False
   cmdCancel.Enabled = False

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

Private Sub txtOFFER_PRICE_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtOFFER_PRICE.Text <> "" And txtQuantity.Text <> "" Then
      txtTOTAL_OFFER_PRICE.Text = Format_Number(val(UnFormat_Number(txtOFFER_PRICE.Text)) * val(UnFormat_Number(txtQuantity.Text)))
   Else
      txtTOTAL_OFFER_PRICE.Text = ""
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOFFER_PRICE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNEGO_PRICE_1_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtNEGO_PRICE_1.Text <> "" And txtQuantity.Text <> "" Then
      txtTOTAL_NEGO_PRICE_1.Text = Format_Number(val(UnFormat_Number(txtNEGO_PRICE_1.Text)) * val(UnFormat_Number(txtQuantity.Text)))
   Else
      txtTOTAL_NEGO_PRICE_1.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtNEGO_PRICE_1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNEGO_PRICE_2_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtNEGO_PRICE_2.Text <> "" And txtQuantity.Text <> "" Then
      txtTOTAL_NEGO_PRICE_2.Text = Format_Number(val(UnFormat_Number(txtNEGO_PRICE_2.Text)) * val(UnFormat_Number(txtQuantity.Text)))
   Else
      txtTOTAL_NEGO_PRICE_2.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtNEGO_PRICE_2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetUI(GRID_SELECT)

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If blnDataChange And Not blnDataSave Then
      Call MsgBox("กรุณา ยืนยัน/ยกเลิก รายการก่อน" _
                  , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Call CheckFlagArrear
   Call ExitForm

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing

   Set f122_service = Nothing
   Set f122_data = Nothing
   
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
