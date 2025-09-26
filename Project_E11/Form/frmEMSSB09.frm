VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB09 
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
      Top             =   6700
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1455
      TabIndex        =   2
      Top             =   6700
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   45
      TabIndex        =   1
      Top             =   6700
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
         Caption         =   "รายละเอียดการเสนอราคาประกวด"
         Height          =   4140
         Left            =   90
         TabIndex        =   17
         Top             =   2160
         Width           =   11475
         Begin EMS.SmartTextBox txtTotOffer 
            Height          =   315
            Left            =   9550
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   3585
            Width           =   1800
            _ExtentX        =   3175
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
         Begin EMS.SmartTextBox txtOffer 
            Height          =   315
            Left            =   7710
            TabIndex        =   51
            Top             =   3585
            Width           =   1800
            _ExtentX        =   3175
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
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   7710
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   3225
            Width           =   1800
            _ExtentX        =   3175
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   7710
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   2865
            Width           =   765
            _ExtentX        =   1349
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
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   10065
            TabIndex        =   43
            Top             =   2860
            Width           =   1300
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   1500
            Left            =   60
            TabIndex        =   26
            Top             =   2505
            Width           =   6615
            Begin EMS.SmartTextBox txtOffEqTypeName 
               Height          =   315
               Left            =   2490
               TabIndex        =   47
               TabStop         =   0   'False
               Top             =   390
               Width           =   3900
               _ExtentX        =   6879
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
            Begin EMS.SmartTextBox txtOffEqTypeCode 
               Height          =   315
               Left            =   1740
               TabIndex        =   48
               TabStop         =   0   'False
               Top             =   390
               Width           =   730
               _ExtentX        =   1296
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
            Begin EMS.SmartTextBox txtAssetEqName 
               Height          =   315
               Left            =   2490
               TabIndex        =   38
               TabStop         =   0   'False
               Top             =   750
               Width           =   3900
               _ExtentX        =   6879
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
            Begin EMS.SmartTextBox txtAssetEqCode 
               Height          =   315
               Left            =   1740
               TabIndex        =   37
               TabStop         =   0   'False
               Top             =   750
               Width           =   735
               _ExtentX        =   1296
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
               Left            =   1740
               TabIndex        =   36
               TabStop         =   0   'False
               Top             =   30
               Width           =   4650
               _ExtentX        =   8202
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
            Begin VB.Label lblAsset 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสครุภัณฑ์สำนักงาน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   150
               TabIndex        =   53
               Top             =   750
               Width           =   1500
            End
            Begin VB.Label lblOffEq 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   150
               TabIndex        =   52
               Top             =   390
               Width           =   1500
            End
            Begin VB.Label lblEq 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   330
               TabIndex        =   35
               Top             =   390
               Width           =   1305
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "รายการพิจารณา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   300
               TabIndex        =   34
               Top             =   30
               Width           =   1365
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2180
            Left            =   60
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   240
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   3836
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSB09.frx":0000
            FormatStyle(2)  =   "frmEMSSB09.frx":015C
            FormatStyle(3)  =   "frmEMSSB09.frx":020C
            FormatStyle(4)  =   "frmEMSSB09.frx":02C0
            FormatStyle(5)  =   "frmEMSSB09.frx":0398
            FormatStyle(6)  =   "frmEMSSB09.frx":0450
            FormatStyle(7)  =   "frmEMSSB09.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB09.frx":0550
         End
         Begin EMS.SmartTextBox txtTotOfferAmt 
            Height          =   315
            Left            =   9550
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   2500
            Width           =   1800
            _ExtentX        =   3175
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
         Begin VB.Label lblOffer 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาที่เสนอ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6780
            TabIndex        =   46
            Top             =   3585
            Width           =   825
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6960
            TabIndex        =   45
            Top             =   3225
            Width           =   645
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7095
            TabIndex        =   44
            Top             =   2865
            Width           =   510
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาเสนอ"
            Height          =   195
            Left            =   7920
            TabIndex        =   19
            Top             =   2505
            Width           =   1515
         End
      End
      Begin EMS.SmartTextBox txtUpdateDatetime 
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
      Begin EMS.SmartTextBox txtUpdateUser 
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
      Begin EMS.SmartTextBox txtCreateDatetime 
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
      Begin EMS.SmartTextBox txtCreateUser 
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
      Begin EMS.SmartTextBox txtTenderDate 
         Height          =   315
         Left            =   5270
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
      Begin EMS.SmartTextBox txtTenderNo 
         Height          =   315
         Left            =   1630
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
      Begin EMS.SmartTextBox txtSupplierName 
         Height          =   315
         Left            =   2490
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   1740
         Width           =   5070
         _ExtentX        =   8943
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
         Left            =   9060
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   660
         Width           =   1920
         _ExtentX        =   3387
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
      Begin EMS.SmartTextBox txtTenderName 
         Height          =   315
         Left            =   1630
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   660
         Width           =   5930
         _ExtentX        =   10451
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
      Begin EMS.SmartTextBox txtSupplierCode 
         Height          =   315
         Left            =   1635
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   1740
         Width           =   825
         _ExtentX        =   1455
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
         Left            =   11010
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   1020
         Width           =   405
         _ExtentX        =   714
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
      Begin MSMask.MaskEdBox mskTenderTime 
         Height          =   300
         Left            =   6990
         TabIndex        =   31
         Top             =   300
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
      Begin EMS.SmartTextBox txtVatType 
         Height          =   315
         Left            =   9060
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1020
         Width           =   1920
         _ExtentX        =   3387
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
         Left            =   1630
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   1020
         Width           =   5930
         _ExtentX        =   10451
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
      Begin EMS.SmartTextBox txtTenderPlace 
         Height          =   315
         Left            =   1630
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1380
         Width           =   9800
         _ExtentX        =   17277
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
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานที่ประกวดราคา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   145
         TabIndex        =   42
         Top             =   1380
         Width           =   1410
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   580
         TabIndex        =   40
         Top             =   1020
         Width           =   975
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
         TabIndex        =   32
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
         TabIndex        =   29
         Top             =   1020
         Width           =   870
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อโครงการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   580
         TabIndex        =   25
         Top             =   660
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิง พ.1-01 เลขที่ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7650
         TabIndex        =   23
         Top             =   660
         Width           =   1335
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เสนอราคา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   280
         TabIndex        =   21
         Top             =   1740
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่โครงการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   190
         TabIndex        =   16
         Top             =   300
         Width           =   1365
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4595
         TabIndex        =   15
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เวลา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6555
         TabIndex        =   14
         Top             =   300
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
Attribute VB_Name = "frmEMSSB09"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB09"
Private Const FORM_TITLE = "รายละเอียดการประกวดราคา"
Private Const SCREEN_ID = "EMSSB09"
Private mSCREEN_NO As String

Private tender_service As clsTender_DAO
Private tender_data As clsTender_DTO

Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mParentForm As Form

Private tender_r_row As Integer

Private blnCommit As Boolean
Private blnNoArrear As Boolean
Private blnDataSave As Boolean
Private blnDataChange As Boolean
Private blnFromEditPrice As Boolean

Private Enum GRID_DATA
   COL_TENDER_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL_GRID
   COL_OFFER_AMT
   COL_TOT_OFFER_AMT
   COL_COUNT
End Enum

Private Enum GRID_DATA_E
   COL_F101_D_ID = GRID_DATA.COL_COUNT
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Private Enum GRID_DATA_P
   COL_F101_P_ID = GRID_DATA.COL_COUNT
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_COUNT
End Enum

Private Enum GRID_DATA_S
   COL_F101_S_ID = GRID_DATA.COL_COUNT
   COL_SERVICE_DESC
   COL_OFF_EQ_ID
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   GRID_SELECT
End Enum

Private Enum TENDER_UPDATE
   COL_F101_D_ID = 0
   COL_OFFER_AMT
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

Public Property Get GET_TENDER_R_ROW() As Integer
   GET_TENDER_R_ROW = tender_r_row
End Property

Public Property Let SET_TENDER_R_ROW(ByVal val As Integer)
   tender_r_row = val
End Property

Public Property Get GET_BLN_EDIT_PRICE() As Boolean
   GET_BLN_EDIT_PRICE = blnFromEditPrice
End Property

Public Property Let SET_BLN_EDIT_PRICE(ByVal val As Boolean)
   blnFromEditPrice = val
End Property

Public Property Get GET_TENDER_DATA() As clsTender_DTO
   Set GET_TENDER_DATA = tender_data
End Property

Public Property Let SET_TENDER_DATA(ByVal val As clsTender_DTO)
   Set tender_data = val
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
   
   Set tender_service = New clsTender_DAO
   Set mCArray = New CgrdArray
   Set mCGridEX = New CGridEX
   
   Call initGrid
   Call LoadControl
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการพิจารณา", 40, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ", 20, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      
      Case gAppType.App_Part_Type_P
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   End Select
   
   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
      
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         Call mCArray.init(GRID_DATA_E.COL_COUNT)
      
      Case gAppType.App_Part_Type_P
         Call mCArray.init(GRID_DATA_P.COL_COUNT)
      
      Case gAppType.App_Part_Type_S
         Call mCArray.init(GRID_DATA_S.COL_COUNT)
   End Select
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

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
   
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtOffer.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdEdit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSave.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdCancel.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   grdData.TabStop = True

   txtOffer.TabStop = True
   
   cmdEdit.TabStop = True
   cmdSave.TabStop = True
   cmdCancel.TabStop = True
   cmdExit.TabStop = True
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         lblAsset.Visible = False
         lblOffEq.Visible = False
         txtAssetEqCode.Visible = False
         txtAssetEqName.Visible = False
         
      Case gAppType.App_Part_Type_P
         lblEq.Visible = False
         
      Case gAppType.App_Part_Type_S
         lblAsset.Visible = False
         lblEq.Visible = False
         lblOffEq.Visible = False
         txtOffEqTypeCode.Visible = False
         txtOffEqTypeName.Visible = False
         txtAssetEqCode.Visible = False
         txtAssetEqName.Visible = False
         
         txtOrderDetail.Multiline = True
         txtOrderDetail.Height = 750
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub EditRowData()
On Error GoTo ErrHandle

   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   mCArray.data(grdData.row, GRID_DATA.COL_OFFER_AMT) = Format_Number(txtOffer.Text)
   mCArray.data(grdData.row, GRID_DATA.COL_TOT_OFFER_AMT) = UnFormat_Number(txtTotOffer.Text)
   
   mCGridEX.RefreshRowIndex (grdData.row)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditRowData")
   Err.Raise gErrhandler.LastErrNo, "EditRowData", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotal()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim totOfferAmt As Double
   
   For i = 1 To mCArray.ItemCount
      totOfferAmt = totOfferAmt + val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_OFFER_AMT)))
   Next
   
   txtTotOfferAmt.Text = Format_Number(totOfferAmt)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim pdata(TENDER_UPDATE.COL_COUNT) As String
   
   tender_data.SET_REC_COUNT = mCArray.ItemCount
   
   For i = 1 To mCArray.ItemCount
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            pdata(TENDER_UPDATE.COL_F101_D_ID) = pdata(TENDER_UPDATE.COL_F101_D_ID) & _
            mCArray.data(i, GRID_DATA_E.COL_F101_D_ID) & "|"
         
         Case gAppType.App_Part_Type_P
            pdata(TENDER_UPDATE.COL_F101_D_ID) = pdata(TENDER_UPDATE.COL_F101_D_ID) & _
            mCArray.data(i, GRID_DATA_P.COL_F101_P_ID) & "|"
         
         Case gAppType.App_Part_Type_S
            pdata(TENDER_UPDATE.COL_F101_D_ID) = pdata(TENDER_UPDATE.COL_F101_D_ID) & _
            mCArray.data(i, GRID_DATA_S.COL_F101_S_ID) & "|"
      End Select
         
      pdata(TENDER_UPDATE.COL_OFFER_AMT) = pdata(TENDER_UPDATE.COL_OFFER_AMT) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_OFFER_AMT)) & "|"
      
      pdata(TENDER_UPDATE.COL_QUANTITY) = pdata(TENDER_UPDATE.COL_QUANTITY) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY), 0) & "|"
   Next
   
   tender_data.SET_F101_D_ID = pdata(TENDER_UPDATE.COL_F101_D_ID)
   tender_data.SET_OFFER_AMT = pdata(TENDER_UPDATE.COL_OFFER_AMT)
   tender_data.SET_OFFER_AMT_NOVAT = pdata(TENDER_UPDATE.COL_OFFER_AMT)
   tender_data.SET_QUANTITY = pdata(TENDER_UPDATE.COL_QUANTITY)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal typeUI As TYPE_UI = ALL)
On Error GoTo ErrHandle

   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim pdata() As String
   Dim tmpData() As String
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         ReDim pdata(GRID_DATA_E.COL_COUNT) As String
      
      Case gAppType.App_Part_Type_P
         ReDim pdata(GRID_DATA_P.COL_COUNT) As String
         
      Case gAppType.App_Part_Type_S
         ReDim pdata(GRID_DATA_S.COL_COUNT) As String
   End Select
   
   Select Case typeUI
      Case ALL
         txtTenderNo.Text = tender_data.GET_TENDER_NO
         txtTenderDate.Text = ThaiDate(tender_data.GET_TENDER_DATE)
         mskTenderTime.Text = IIf(tender_data.GET_TENDER_TIME <> "", tender_data.GET_TENDER_TIME, gConstMskTime)
         txtTenderName.Text = tender_data.GET_TENDER_NAME
         txtTenderPlace.Text = tender_data.GET_TENDER_PLACE
         txtRemark.Text = tender_data.GET_REMARK
         txtF101No.Text = tender_data.GET_F101_NO
         txtSupplierCode.Text = tender_data.GET_SUPPLIER_CODE
         txtSupplierName.Text = tender_data.GET_SUPPLIER_NAME
         txtVatType.Text = tender_data.GET_VAT_TYPE
         txtVAT.Text = tender_data.GET_VAT_RATE
         
         mCArray.Clear
         
         For i = 1 To tender_data.GET_ARRAY_D.ItemCount
            If Not tender_data.GetRowDataDetail(1, tmpData, i) Then GoTo BEFORE_EXIT
            
            pdata(GRID_DATA.COL_TENDER_ORDER_NO) = Format_Number(tmpData(LST_TENDERD.COL_TENDER_ORDER_NO), 0)
            pdata(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(LST_TENDERD.COL_QUANTITY), 0, , True)
            pdata(GRID_DATA.COL_OFFER_AMT) = Format_Number(tmpData(LST_TENDERD.COL_OFFER_PRICE), , , True)
            pdata(GRID_DATA.COL_TOT_OFFER_AMT) = Format_Number(tmpData(LST_TENDERD.COL_TOT_OFFER_PRICE), , , True)
               
            Select Case gCurrAppPartType
               Case gAppType.App_Part_Type_E
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(LST_TENDERD_E.COL_ORDER_DETAIL) <> "", tmpData(LST_TENDERD_E.COL_ORDER_DETAIL), tmpData(LST_TENDERD_E.COL_EQ_TYPE_NAME))
                  pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_TENDERD_E.COL_UNIT_NAME)
                  
                  pdata(GRID_DATA_E.COL_UNIT_ID) = tmpData(LST_TENDERD_E.COL_UNIT_ID)
                  pdata(GRID_DATA_E.COL_ORDER_DETAIL) = tmpData(LST_TENDERD_E.COL_ORDER_DETAIL)
                  pdata(GRID_DATA_E.COL_F101_D_ID) = tmpData(LST_TENDERD_E.COL_F101_D_ID)
                  pdata(GRID_DATA_E.COL_EQ_TYPE_CODE) = tmpData(LST_TENDERD_E.COL_EQ_TYPE_CODE)
                  pdata(GRID_DATA_E.COL_EQ_TYPE_NAME) = tmpData(LST_TENDERD_E.COL_EQ_TYPE_NAME)
               
               Case gAppType.App_Part_Type_P
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(LST_TENDERD_P.COL_ORDER_DETAIL) <> "", tmpData(LST_TENDERD_P.COL_ORDER_DETAIL), tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_NAME))
                  pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_TENDERD_P.COL_UNIT_NAME)
                  
                  pdata(GRID_DATA_P.COL_F101_P_ID) = tmpData(LST_TENDERD_P.COL_F101_P_ID)
                  pdata(GRID_DATA_P.COL_UNIT_ID) = tmpData(LST_TENDERD_E.COL_UNIT_ID)
                  pdata(GRID_DATA_P.COL_ORDER_DETAIL) = tmpData(LST_TENDERD_E.COL_ORDER_DETAIL)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_ID)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_CODE)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_NAME)
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = tmpData(LST_TENDERD_P.COL_OFF_EQ_TYPE_CODE)
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = tmpData(LST_TENDERD_P.COL_OFF_EQ_TYPE_NAME)
                  
               Case gAppType.App_Part_Type_S
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = tmpData(LST_TENDERD_S.COL_SERVICE_DESC)
                  pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_TENDERD_S.COL_UNIT)
                  
                  pdata(GRID_DATA_S.COL_F101_S_ID) = tmpData(LST_TENDERD_S.COL_F101_S_ID)
                  pdata(GRID_DATA_S.COL_OFF_EQ_ID) = tmpData(LST_TENDERD_S.COL_OFF_EQ_ID)
                  pdata(GRID_DATA_S.COL_SERVICE_DESC) = tmpData(LST_TENDERD_S.COL_SERVICE_DESC)
            End Select
            
            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next

         mCGridEX.Rebind

         txtCreateUser.Text = tender_data.GET_CREATE_USER
         txtCreateDatetime.Text = ThaiDate(tender_data.GET_CREATE_DATETIME)
         txtUpdateUser.Text = tender_data.GET_UPDATE_USER
         txtUpdateDatetime.Text = ThaiDate(tender_data.GET_UPDATE_DATETIME)

         Call SetUI(GRID_SELECT)

      Case GRID_SELECT
         If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
         
         Dim rowSelect As Integer
         
         rowSelect = grdData.row
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               txtOrderDetail.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_ORDER_DETAIL)
               txtOffEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_CODE)
               txtOffEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_NAME)
            
            Case gAppType.App_Part_Type_P
               txtOrderDetail.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ORDER_DETAIL)
               txtOffEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_CODE)
               txtOffEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_NAME)
               txtAssetEqCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_CODE)
               txtAssetEqName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_NAME)
            
            Case gAppType.App_Part_Type_S
               txtOrderDetail.Text = mCArray.data(rowSelect, GRID_DATA_S.COL_SERVICE_DESC)
         End Select
         
         txtQuantity.Text = mCArray.data(rowSelect, GRID_DATA.COL_QUANTITY)
         txtUnitName.Text = mCArray.data(rowSelect, GRID_DATA.COL_UNIT_NAME)
         txtOffer.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_OFFER_AMT), , , True)
         txtTotOffer.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_TOT_OFFER_AMT), , , True)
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
      If val(mCArray.data(i, GRID_DATA.COL_OFFER_AMT)) = 0 Then
         blnNoArrear = False
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFlagArrear")
   Err.Raise gErrhandler.LastErrNo, "SetFlagArrear", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Validate = False
   
   Dim i As Integer
   Dim haveNoArrear As Boolean
   
   haveNoArrear = True
   
   For i = 1 To mCArray.ItemCount
      If val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_OFFER_AMT))) = 0 Then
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

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle

   ValidateDetail = False

   If Not AccValidate_Number(txtOffer.Text, lblOffer.Caption, True, False) Then
      mLock.UnlockUI
      If txtOffer.Enabled And txtOffer.Visible Then
         txtOffer.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtOffer.Text) <> _
      UnFormat_Number(tender_data.GET_ARRAY_D.data(grdData.row, GRID_DATA.COL_OFFER_AMT)) Then
      blnDataChange = True
      blnDataSave = False
   Else
      blnDataChange = False
   End If
   
   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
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

   txtOffer.Enabled = blnFromEditPrice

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
   
   If Not tender_service.UpdTenderD(tender_data) Then GoTo BEFORE_EXIT
   
   tender_data.SET_OFFER_AMT = UnFormat_Number(txtTotOfferAmt.Text)
   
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

   If Not tender_service.LstTenderD(tender_data) Then GoTo BEFORE_EXIT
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

Private Sub txtOffer_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtOffer.Text <> "" And txtQuantity.Text <> "" Then
      txtTotOffer.Text = Format_Number(val(UnFormat_Number(txtOffer.Text)) * _
                                    val(UnFormat_Number(txtQuantity.Text)))
   Else
      txtTotOffer.Text = ""
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOffer_Change")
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
   
   Set tender_service = Nothing
   Set tender_data = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
