VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS604 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7155
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11775
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7155
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10255
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1605
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3045
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   135
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4500
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5940
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การเสนอราคา"
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการเสนอราคา"
         Height          =   4815
         Left            =   30
         TabIndex        =   23
         Top             =   1380
         Width           =   11595
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   1215
            Left            =   45
            TabIndex        =   38
            Top             =   3540
            Width           =   11295
            Begin VB.CommandButton cmdEditGrid 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   10050
               TabIndex        =   4
               Top             =   75
               Width           =   1230
            End
            Begin EMS.SmartTextBox txtPART_NAME 
               Height          =   315
               Left            =   2850
               TabIndex        =   39
               TabStop         =   0   'False
               Top             =   435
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
            Begin EMS.SmartTextBox txtQUANTITY 
               Height          =   315
               Left            =   5355
               TabIndex        =   40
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
               InputStyle      =   1
               MaxValue        =   999999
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
            Begin EMS.SmartTextBox txtMAKE_CODE 
               Height          =   315
               Left            =   1035
               TabIndex        =   50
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
            Begin EMS.SmartTextBox txtMAKE_NAME 
               Height          =   315
               Left            =   1635
               TabIndex        =   51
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
            Begin EMS.SmartTextBox txtPART_CODE 
               Height          =   315
               Left            =   1035
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   435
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
            Begin EMS.SmartTextBox txtOFFER_PRICE 
               Height          =   315
               Left            =   7545
               TabIndex        =   1
               Top             =   75
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   9999999.99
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
            Begin EMS.SmartTextBox txtNEGO_PRICE_1 
               Height          =   315
               Left            =   7545
               TabIndex        =   2
               Top             =   435
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   9999999.99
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
            Begin EMS.SmartTextBox txtNEGO_PRICE_2 
               Height          =   315
               Left            =   7545
               TabIndex        =   3
               Top             =   795
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   9999999.99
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
            Begin EMS.SmartTextBox txtTOTAL_OFFER_PRICE 
               Height          =   315
               Left            =   8595
               TabIndex        =   53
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
            Begin EMS.SmartTextBox txtTOTAL_NEGO_PRICE_1 
               Height          =   315
               Left            =   8595
               TabIndex        =   54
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
               Left            =   8595
               TabIndex        =   55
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
            Begin EMS.SmartTextBox txtDESCRIPTION 
               Height          =   315
               Left            =   945
               TabIndex        =   60
               TabStop         =   0   'False
               Top             =   90
               Width           =   3720
               _ExtentX        =   6562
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
               Caption         =   "รายละเอียด"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   45
               TabIndex        =   61
               Top             =   90
               Width           =   810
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
               TabIndex        =   49
               Top             =   90
               Width           =   900
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อรองครั้งที่ 2 หน่วยละ"
               Height          =   195
               Left            =   5565
               TabIndex        =   45
               Top             =   855
               Width           =   1935
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   30
               TabIndex        =   44
               Top             =   495
               Width           =   960
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4815
               TabIndex        =   43
               Top             =   135
               Width           =   495
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาเสนอ หน่วยละ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   6150
               TabIndex        =   42
               Top             =   135
               Width           =   1350
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อรอง หน่วยละ"
               Height          =   195
               Left            =   6075
               TabIndex        =   41
               Top             =   495
               Width           =   1425
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2940
            Left            =   60
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   240
            Width           =   11475
            _ExtentX        =   20241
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
            FormatStyle(1)  =   "frmEMSS604.frx":0000
            FormatStyle(2)  =   "frmEMSS604.frx":015C
            FormatStyle(3)  =   "frmEMSS604.frx":020C
            FormatStyle(4)  =   "frmEMSS604.frx":02C0
            FormatStyle(5)  =   "frmEMSS604.frx":0398
            FormatStyle(6)  =   "frmEMSS604.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS604.frx":0530
         End
         Begin EMS.SmartTextBox txtTOTAL_COL_OFFER_PRICE 
            Height          =   315
            Left            =   7500
            TabIndex        =   56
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
            Left            =   9945
            TabIndex        =   57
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
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อรอง"
            Height          =   255
            Left            =   8940
            TabIndex        =   26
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
            TabIndex        =   25
            Top             =   3225
            Width           =   1095
         End
      End
      Begin EMS.SmartTextBox txtUpdate_Datetime 
         Height          =   315
         Left            =   9720
         TabIndex        =   8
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
      Begin EMS.SmartTextBox txtUpdate_User 
         Height          =   315
         Left            =   6435
         TabIndex        =   9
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
      Begin EMS.SmartTextBox txtCreate_Datetime 
         Height          =   315
         Left            =   3750
         TabIndex        =   10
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
      Begin EMS.SmartTextBox txtCreate_User 
         Height          =   315
         Left            =   690
         TabIndex        =   11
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
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Index           =   0
         Left            =   4740
         TabIndex        =   16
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
         Left            =   1500
         TabIndex        =   17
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
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Index           =   1
         Left            =   6855
         TabIndex        =   18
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
         Left            =   1995
         TabIndex        =   27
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
      Begin EMS.SmartTextBox txtRef_101 
         Height          =   315
         Left            =   8910
         TabIndex        =   29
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
         TabIndex        =   36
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
      Begin EMS.SmartTextBox txtSuppiler_no 
         Height          =   315
         Left            =   1500
         TabIndex        =   46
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
         Left            =   10950
         TabIndex        =   47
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
         Left            =   8910
         TabIndex        =   58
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
         Left            =   8910
         TabIndex        =   62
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
         Left            =   11295
         TabIndex        =   59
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
         TabIndex        =   48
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
         TabIndex        =   37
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
         TabIndex        =   30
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
         TabIndex        =   28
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
         TabIndex        =   22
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
         TabIndex        =   21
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
         TabIndex        =   20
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
         TabIndex        =   19
         Top             =   300
         Width           =   315
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   15
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8730
         TabIndex        =   14
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2985
         TabIndex        =   13
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   165
         TabIndex        =   12
         Top             =   6300
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   34
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1605
      TabIndex        =   35
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS604"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS604"
Private Const FORM_TITLE = "รายละเอียดการเสนอราคา"
Private Const SCREEN_ID = "EMSS604"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Dim mavarData() As Variant
Dim mRowCount As Long

Private pData() As String

'ข้อมูล showdata all
Private msDoc_no As String
Private msDoc_date1 As String
Private msDoc_date2 As String
Private msDoc_time As String
Private msRef_101 As String
Private msSuppiler_name As String
Private msMoney_type As String

Private mF122_ID As String
Private mF122_R_ID As String
Private mReq_type As String
Private mProcureType As String
Private mSUPPLIER_ID As String
Private mSUPPLIER_NAME As String
Private mSUPPLIER_NO As String
Private mSERVICE_OPTION As String
Private mVAT_RATE As String
Private mStyle As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private m_LET_UPDATE_USER As String
Private m_LET_UPDATE_DATETIME As String
Private m_GET_UPDATE_USER As String
Private m_GET_UPDATE_DATETIME As String
Private mVAT_TYPE As String
Private haveZero As Boolean

Private Type TypeInput_Stack
   MAKE_ID As String
   make_code As String
   MAKE_NAME As String
   TOTAL_OFFER_PRICE As String
   TOTAL_NEGO_PRICE As String
   TOTAL_NEGO_PRICE_1 As String
   TOTAL_NEGO_PRICE_2 As String
   F122_R_ID As String
End Type
Private mF122_604 As TypeInput_Stack

Private m_blnChoose As Boolean
Private mTOTAL_COL_OFFER_PRICE As String
Private mTOTAL_COL_NEGO_PRICE As String

Private dTOTAL_COL_OFFER_PRICE As Double
Private dTOTAL_COL_NEGO_PRICE As Double

Private OLD_OFFER_PRICE As String
Private OLD_NEGO_PRICE_1 As String
Private OLD_NEGO_PRICE_2 As String

'Private Const DETAIL_CONST_NO = 0
'Private Const DETAIL_CONST_QUANTITY = 1
'Private Const DETAIL_CONST_UNIT_SHORT_NAME = 2
'Private Const DETAIL_CONST_PART_CODE = 3
'Private Const DETAIL_CONST_PART_NAME = 4
'Private Const DETAIL_CONST_OFFER_PRICE = 5
'Private Const DETAIL_CONST_TOTAL_OFFER_PRICE = 6
'Private Const DETAIL_CONST_FINAL_NEGO_PRICE = 7
'Private Const DETAIL_CONST_TOTAL_NEGO_PRICE = 8
'Private Const DETAIL_CONST_NEGO_PRICE = 9
'Private Const DETAIL_CONST_NEGO_PRICE_1 = 10
'Private Const DETAIL_CONST_NEGO_PRICE_2 = 11
'Private Const DETAIL_CONST_F122_ID = 12
'Private Const DETAIL_CONST_SUPPLIER_ID = 13
'Private Const DETAIL_CONST_SUPPLIER_CODE = 14
'Private Const DETAIL_CONST_SUPPLIER_NAME = 15
'Private Const DETAIL_CONST_VAT_TYPE = 16
'Private Const DETAIL_CONST_VATE_RATE = 17
'Private Const DETAIL_CONST_PART_ID = 18
'Private Const DETAIL_CONST_MAKE_ID = 19
'Private Const DETAIL_CONST_MAKE_CODE = 20
'Private Const DETAIL_CONST_MAKE_NAME = 21
'Private Const DETAIL_CONST_UNIT_ID = 22
'Private Const DETAIL_CONST_UNIT_CODE = 23
'Private Const DETAIL_CONST_DOH_NO = 24
'Private Const DETAIL_CONST_COL_COUNT = 25

Private Const DETAIL_CONST_NO = 0
Private Const DETAIL_CONST_QUANTITY = 1
Private Const DETAIL_CONST_UNIT_SHORT_NAME = 2
Private Const DETAIL_CONST_PART_CODE = 3
Private Const DETAIL_CONST_PART_NAME = 4
Private Const DETAIL_CONST_DOH_NO = 5
Private Const DETAIL_CONST_OFFER_PRICE = 6
Private Const DETAIL_CONST_TOTAL_OFFER_PRICE = 7
Private Const DETAIL_CONST_FINAL_NEGO_PRICE = 8
Private Const DETAIL_CONST_TOTAL_NEGO_PRICE = 9
Private Const DETAIL_CONST_NEGO_PRICE = 10
Private Const DETAIL_CONST_NEGO_PRICE_1 = 11
Private Const DETAIL_CONST_NEGO_PRICE_2 = 12
Private Const DETAIL_CONST_F122_ID = 13
Private Const DETAIL_CONST_SUPPLIER_ID = 14
Private Const DETAIL_CONST_SUPPLIER_CODE = 15
Private Const DETAIL_CONST_SUPPLIER_NAME = 16
Private Const DETAIL_CONST_VAT_TYPE = 17
Private Const DETAIL_CONST_VATE_RATE = 18
Private Const DETAIL_CONST_PART_ID = 19
Private Const DETAIL_CONST_MAKE_ID = 20
Private Const DETAIL_CONST_MAKE_CODE = 21
Private Const DETAIL_CONST_MAKE_NAME = 22
Private Const DETAIL_CONST_UNIT_ID = 23
Private Const DETAIL_CONST_UNIT_CODE = 24
Private Const DETAIL_CONST_COL_COUNT = 25

Private Const SERVICE_CONST_NO = 0
Private Const SERVICE_CONST_QUANTITY = 1
Private Const SERVICE_CONST_UNIT = 2
Private Const SERVICE_CONST_DOH_NO = 3
Private Const SERVICE_CONST_DESCRIPTION = 4
Private Const SERVICE_CONST_OFFER_PRICE = 5
Private Const SERVICE_CONST_TOTAL_OFFER_PRICE = 6
Private Const SERVICE_CONST_FINAL_NEGO_PRICE = 7
Private Const SERVICE_CONST_TOTAL_NEGO_PRICE = 8
Private Const SERVICE_CONST_NEGO_PRICE = 9
Private Const SERVICE_CONST_NEGO_PRICE_1 = 10
Private Const SERVICE_CONST_NEGO_PRICE_2 = 11
Private Const SERVICE_CONST_F122_ID = 12
Private Const SERVICE_CONST_SUPPLIER_ID = 13
Private Const SERVICE_CONST_SUPPLIER_CODE = 14
Private Const SERVICE_CONST_SUPPLIER_NAME = 15
Private Const SERVICE_CONST_VAT_TYPE = 16
Private Const SERVICE_CONST_VATE_RATE = 17
Private Const SERVICE_CONST_SERVICE_PRIVATE_ID = 18
Private Const SERVICE_CONST_SEQ_NO = 19
Private Const SERVICE_CONST_COL_COUNT = 20

Private OldmskBid_Time As String
Private OldtxtDate As String
Private OldtxtF122_no As String
Private OldtxtMAKE_CODE As String
Private OldtxtMAKE_NAME As String
Private OldtxtNEGO_PRICE_1 As String
Private OldtxtNEGO_PRICE_2 As String
Private OldtxtOFFER_PRICE As String
Private OldtxtPART_CODE As String
Private OldtxtPART_NAME As String
Private OldtxtQUANTITY As String
Private OldtxtRef_101 As String
Private OldtxtRemark As String
Private OldtxtSuppiler_name As String
Private OldtxtSuppiler_no As String
Private OldtxtTOTAL_COL_NEGO_PRICE As String
Private OldtxtTOTAL_COL_OFFER_PRICE As String
Private OldtxtTOTAL_NEGO_PRICE_1 As String
Private OldtxtTOTAL_NEGO_PRICE_2 As String
Private OldtxtTOTAL_OFFER_PRICE As String
Private OldtxtVAT As String
Private OldtxtDESCRIPTION As String
Private blnCommit As Boolean
Private m_l603_LEFT As Long
Private m_l603_TOP As Long

Private mFrm603 As Form

Public Property Let SetFrm603(pFrm As Form)
   Set mFrm603 = pFrm
End Property

Public Property Let lF122_ID(pData As String)
   mF122_ID = pData
End Property
Public Property Let lF122_R_ID(pData As String)
   mF122_R_ID = pData
End Property
Public Property Let lSUPPLIER_ID(pData As String)
   mSUPPLIER_ID = pData
End Property
Public Property Let lSUPPLIER_NO(pData As String)
   mSUPPLIER_NO = pData
End Property
Public Property Let lSUPPLIER_NAME(pData As String)
   mSUPPLIER_NAME = pData
End Property
Public Property Let lSERVICE_OPTION(pData As String)
   mSERVICE_OPTION = pData
End Property
Public Property Let lREQ_TYPE(pData As String)
   mReq_type = pData
End Property
Public Property Let lVAT_RATE(pData As String)
   mVAT_RATE = pData
End Property
Public Property Let lVAT_TYPE(pData As String)
   mVAT_TYPE = pData
End Property
Public Property Let lStyle(pData As String)
   mStyle = pData
End Property
Public Property Let lCREATE_USER(pData As String)
   mCREATE_USER = pData
End Property
Public Property Let lCREATE_DATETIME(pData As String)
   mCREATE_DATETIME = pData
End Property
Public Property Let lUPDATE_USER(pData As String)
   m_LET_UPDATE_USER = pData
End Property
Public Property Let lUPDATE_DATETIME(pData As String)
   m_LET_UPDATE_DATETIME = pData
End Property
Public Property Let l603_TOP(pData As Long)
   m_l603_TOP = pData
End Property
Public Property Let l603_LEFT(pData As Long)
   m_l603_LEFT = pData
End Property


Public Property Get gUpdate_user() As String
   gUpdate_user = m_GET_UPDATE_USER
End Property
Public Property Get gUpdate_datetime() As String
   gUpdate_datetime = m_GET_UPDATE_DATETIME
End Property
Public Property Get ChooseSave() As String
   ChooseSave = m_blnChoose
End Property
Public Property Get TOTAL_COL_OFFER_PRICE() As String
   TOTAL_COL_OFFER_PRICE = mTOTAL_COL_OFFER_PRICE
End Property
Public Property Get TOTAL_COL_NEGO_PRICE() As String
   TOTAL_COL_NEGO_PRICE = mTOTAL_COL_NEGO_PRICE
End Property

Private Sub cmdDate_Click(Index As Integer)
   
   txtDate(Index).Text = GetCalendarDate(txtDate(Index).Text)

End Sub



Private Sub cmdEditGrid_Click()
On Error GoTo ErrHandle
Dim RowCount As Long
Dim i As Long
Dim iRow As Long
Dim dtotal As Double
Dim str_OFFER_PRICE As String
Dim str_NEGO_PRICE_1 As String
Dim str_NEGO_PRICE_2 As String
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
      
      If Not IsNumeric(Trim$(txtOFFER_PRICE.Text)) Then
         MsgBox "ราคาเสนอต้องมากกว่าศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         txtOFFER_PRICE.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      iRow = grdData.row

      str_OFFER_PRICE = Trim$(txtOFFER_PRICE.Text)
      str_NEGO_PRICE_1 = Trim$(txtNEGO_PRICE_1.Text)
      str_NEGO_PRICE_2 = Trim$(txtNEGO_PRICE_2.Text)

      If str_OFFER_PRICE = "" Then str_OFFER_PRICE = "0.00" ': txtOFFER_PRICE.Text = "0.00"
      If str_NEGO_PRICE_1 = "" Then str_NEGO_PRICE_1 = "0.00": txtNEGO_PRICE_1.Text = "0.00"
      If str_NEGO_PRICE_2 = "" Then str_NEGO_PRICE_2 = "0.00": txtNEGO_PRICE_2.Text = "0.00"
      
      Call ChangeData_Grid("OFFER_PRICE")
      Call ChangeData_Grid("NEGO_PRICE_1")
      Call ChangeData_Grid("NEGO_PRICE_2")
      
      Call SaveOld
      mCGridEx.RefreshRowIndex (iRow)
      Call GetOld
      
      'Case "OFFER_PRICE"
         If str_OFFER_PRICE <> "0.00" Then
            dtotal = 0
            RowCount = grdData.RowCount
            For i = 1 To RowCount
               If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                  dtotal = dtotal + CDbl_EX(mCArray(i, DETAIL_CONST_TOTAL_OFFER_PRICE))
               Else
                  dtotal = dtotal + CDbl_EX(mCArray(i, SERVICE_CONST_TOTAL_OFFER_PRICE))
               End If
            Next
            txtTOTAL_COL_OFFER_PRICE.Text = Format_Number(Trim$(CStr(dtotal)), 2, True)
         Else
            txtTOTAL_COL_OFFER_PRICE.Text = "0.00"
         End If
      
      
      'Case "NEGO_PRICE"
      dtotal = 0
      RowCount = grdData.RowCount
      If RowCount > 0 Then
         For i = 1 To RowCount
               If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                  If mCArray(i, DETAIL_CONST_TOTAL_NEGO_PRICE) <> "" _
                  And mCArray(i, DETAIL_CONST_TOTAL_NEGO_PRICE) <> "0" _
                  And mCArray(i, DETAIL_CONST_TOTAL_NEGO_PRICE) <> "0.00" Then
                     dtotal = dtotal + CDbl_EX(mCArray(i, DETAIL_CONST_TOTAL_NEGO_PRICE))
                  Else
                     dtotal = dtotal + CDbl_EX(mCArray(i, DETAIL_CONST_TOTAL_OFFER_PRICE))
                  End If
               Else
                  If mCArray(i, SERVICE_CONST_TOTAL_NEGO_PRICE) <> "" _
                  And mCArray(i, SERVICE_CONST_TOTAL_NEGO_PRICE) <> "0" _
                  And mCArray(i, SERVICE_CONST_TOTAL_NEGO_PRICE) <> "0.00" Then
                     dtotal = dtotal + CDbl_EX(mCArray(i, SERVICE_CONST_TOTAL_NEGO_PRICE))
                  Else
                     dtotal = dtotal + CDbl_EX(mCArray(i, SERVICE_CONST_TOTAL_OFFER_PRICE))
                  End If
               End If
         Next
         txtTOTAL_COL_NEGO_PRICE.Text = Format_Number(Trim$(CStr(dtotal)), 2, True)
      End If
      
   If Not cmdCancel.Enabled Then
         cmdCancel.Enabled = True
   End If
   If Not cmdSave.Enabled Then
         cmdSave.Enabled = True
   End If
   
   blnCommit = False
   grdData.row = iRow
'''   mCGridEx.Rebind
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
'   If Not Check_Offer_price Then
'      GoTo BEFORE_EXIT
'   End If
   
   If Not blnCommit Then
      MsgBox "กรุณา ยืนยัน/ยกเลิก รายการก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   Me.Hide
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

Public Function Login() As Boolean
   Login = True
   
End Function



Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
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
Dim num_w As Long
Dim num_h As Long
    
   Set mLock = New clsLockUI
   Call mLock.init(Me)
    
   If Not mLock.lockUI Then
      Exit Sub
   End If
  
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdEditGrid.tag = "CONFIRM"
   Call InitForm_Style(Me, True, True, True)
  
   OLD_OFFER_PRICE = ""
   OLD_NEGO_PRICE_1 = ""
   OLD_NEGO_PRICE_2 = ""
   m_GET_UPDATE_USER = ""
   m_GET_UPDATE_DATETIME = ""
   m_blnChoose = False
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
    
   'Call CenterForm(Me)
   'Frm.Move (Screen.Width - Frm.Width) \ 2, (Screen.Height - Frm.Height) \ 2
   
   frmEMSS604.Top = m_l603_TOP
   frmEMSS604.Left = m_l603_LEFT
   
   Call PreCondition
   Call SetButton(edit)
   Call Showdata
   
   If mStyle = "VIEW" Then
      'grdData.Enabled = False
      cmdSave.Enabled = False
      cmdCancel.Enabled = False
      txtOFFER_PRICE.Enabled = False
      txtTOTAL_OFFER_PRICE.Enabled = False
      txtTOTAL_COL_OFFER_PRICE.Enabled = False
      txtNEGO_PRICE_1.Enabled = False
      txtNEGO_PRICE_2.Enabled = False
      txtTOTAL_NEGO_PRICE_1.Enabled = False
      txtTOTAL_NEGO_PRICE_2.Enabled = False
      txtTOTAL_COL_NEGO_PRICE.Enabled = False
      cmdEditGrid.Enabled = False
   Else
      Call SaveOld
   End If
   
   blnCommit = True
   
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

Public Sub Showdata()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim sData As String

Dim sSSERVICE_OPTION As String
Dim sF122_ID As String
Dim sSUPPLIER_ID As String
Dim sHaveLike As String
Dim sTEMP As String
Dim sQUANTITY As String
Dim sTOTAL As String
Dim sOFFER As String
Dim sTOTAL_OFFER As String
Dim sNEGO0 As String
Dim sNEGO1 As String
Dim sNEGO2 As String
Dim sREQ_TYPE As String
Dim RowCount As Long
Dim i As Long
   
   
   
'   msDoc_no = frmEMSS603.sDoc_no
'   msDoc_date1 = frmEMSS603.sDoc_date1
'   msDoc_date2 = frmEMSS603.sDoc_date2
'   msDoc_time = frmEMSS603.sDoc_time
'   msRef_101 = frmEMSS603.sRef_101
'   msSuppiler_name = frmEMSS603.sSuppiler_name
'   msMoney_type = frmEMSS603.sMoney_type
'
'   If msDoc_no = "" Then
'      Exit Sub
'   End If

   sREQ_TYPE = mReq_type
   If Trim$(sREQ_TYPE) = "" Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mFrm603 Is Nothing Then
      txtF122_no.Text = mFrm603.txtF122_no.Text
      txtDate(0).Text = mFrm603.mskDate(0).Text
      txtDate(1).Text = mFrm603.mskDate(1).Text
      mskBid_Time.Text = mFrm603.mskBid_Time.Text
      txtRemark.Text = mFrm603.txtRemark.Text
      txtRef_101.Text = mFrm603.txtRef_101.Text
   End If
   txtSuppiler_no.Text = mSUPPLIER_NO
   txtSuppiler_name.Text = mSUPPLIER_NAME
   txtVAT.Text = mVAT_RATE
   
   '20/04/2548
    If mVAT_TYPE = "N" Then
       txtVAT_TYPE.Text = "ไม่อยู่ในระบบ VAT"
    ElseIf mVAT_TYPE = "E" Then
       txtVAT_TYPE.Text = "ราคาไม่รวม VAT"
    Else
       txtVAT_TYPE.Text = "ราคารวม VAT"
    End If
   '20/04/2548
   
   txtCreate_User.Text = mCREATE_USER
   txtCreate_Datetime.Text = mCREATE_DATETIME
   
   If Trim$(m_GET_UPDATE_USER) = "" Then
      txtUpdate_User.Text = m_LET_UPDATE_USER
      m_GET_UPDATE_USER = m_LET_UPDATE_USER
   Else
      txtUpdate_User.Text = m_GET_UPDATE_USER
   End If
   
   If Trim$(m_GET_UPDATE_DATETIME) = "" Then
      txtUpdate_Datetime.Text = m_LET_UPDATE_DATETIME
      m_GET_UPDATE_DATETIME = m_LET_UPDATE_DATETIME
   Else
      txtUpdate_Datetime.Text = m_GET_UPDATE_DATETIME
   End If
   
      
   sSSERVICE_OPTION = mSERVICE_OPTION
   sF122_ID = mF122_ID
   sSUPPLIER_ID = mSUPPLIER_ID
      
     
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
     
   If sSSERVICE_OPTION <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sSSERVICE_OPTION) Then GoTo BEFORE_EXIT
   End If
   
   If sF122_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F122_ID", sF122_ID) Then GoTo BEFORE_EXIT
   End If
   
   If sSUPPLIER_ID <> "" Then
      'Call ReplaceStarWithPercent(sOrg_name, sOrg_name_like)
      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID) Then GoTo BEFORE_EXIT
   End If
           
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'################################# CALL SERVICE ######################################
   
   '########### DETAIL
   If sREQ_TYPE = gFlagForRepair.Repair Or sREQ_TYPE = gFlagForRepair.Stock Then
'                  rcode = gSASc.CallService("E6_LstF122_D", pSASD, CALL_SERVICE_TIMEOUT)
'
'                  If rcode <= 0 Then
'                     gDetail = gSASc.GetLastError
'                     Call MsgBox(GetMsg(Load_Data_Fail), vbExclamation)
'                     GoTo BEFORE_EXIT
'                  End If
                  If Not CallService(gSASc, "E6_LstF122_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
                  
                  'Check data
                  pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
                  pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
                  pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
                  If pCode <> 0 Then
                     Select Case val(pCode)
                        Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_DUPLICATE_DATA ' 1003
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_DATA_NOT_FOUND ' 1004
                           gDetail = pMsg
                           Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_INVALID_PRECONDITION ' 1005
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_INVALID_DATABASE ' 1006
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_OVER_MAX_LIMIT_ROW ' 1007
                     End Select
                  End If
                  
                  mCArray.Clear
                  sData = gSASc.SASDGetValue(rcode, "ROWS")
                  RowCount = val(sData)
               
                  ReDim pData((DETAIL_CONST_COL_COUNT + 3) - 1) As String
               '   If Not mLock.LockUI Then
               '      Exit Sub
               '   End If
               
                  dTOTAL_COL_OFFER_PRICE = 0
                  dTOTAL_COL_NEGO_PRICE = 0
                  For i = 0 To RowCount - 1
                     pData(DETAIL_CONST_NO) = i + 1
                     pData(DETAIL_CONST_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]"), 0, True)
                     sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
                     
                     pData(DETAIL_CONST_UNIT_SHORT_NAME) = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME" & "[" & i & "]")
                     pData(DETAIL_CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]")
                     pData(DETAIL_CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "PART_NAME" & "[" & i & "]")
                     
                     '################################# OFFER_PRICE #####################################
                     sTEMP = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
                     If Trim$(sTEMP) = "" Then
                        pData(DETAIL_CONST_OFFER_PRICE) = "0.00"
                     Else
                        pData(DETAIL_CONST_OFFER_PRICE) = Format_Number(Trim$(gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")), 2, True)
                     End If
                     'FIND TOTAL_OFFER_PRICE
                     If Trim$(sTEMP) = "0.00" Then
                        sTOTAL = "0.00"
                     Else
                        sTOTAL = CStr(CLng(sQUANTITY) * CDbl_EX(sTEMP))
                     End If
                     'FIND TOTAL_COL_OFFER_PRICE
                     dTOTAL_COL_OFFER_PRICE = dTOTAL_COL_OFFER_PRICE + CDbl_EX(sTOTAL)
                     'pData(CONST_TOTAL_OFFER_PRICE) = gSASc.SASDGetValue(rcode, "TOTAL_OFFER_PRICE" & "[" & i & "]")
                     pData(DETAIL_CONST_TOTAL_OFFER_PRICE) = Format_Number(Trim$(sTOTAL), 2, True)
                     sTOTAL_OFFER = Format_Number(Trim$(sTOTAL), 2, True)
                     sOFFER = Format_Number(Trim$(sTOTAL), 2, False)
                     
                     '################################# NEGO_PRICE #####################################
                     sNEGO0 = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
                     sNEGO1 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_1" & "[" & i & "]")
                     sNEGO2 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
                     Call FindMin(sNEGO0, sNEGO1, sNEGO2, sTEMP)
                     
                     pData(DETAIL_CONST_NEGO_PRICE) = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
                     pData(DETAIL_CONST_NEGO_PRICE_1) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_1" & "[" & i & "]")
                     pData(DETAIL_CONST_NEGO_PRICE_2) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
                     
                     pData(DETAIL_CONST_FINAL_NEGO_PRICE) = Format_Number(Trim$(sTEMP), 2, True)
                     
                     'FIND TOTAL_NEGO_PRICE
                     If Trim$(sTEMP) = "0.00" Then
                        sTOTAL = "0.00"
                     Else
                        sTOTAL = CStr(CLng(sQUANTITY) * CDbl_EX(sTEMP))
                     End If
                     'FIND TOTAL_COL_NEGO_PRICE
                     
                     If sTOTAL <> "0.00" Then
                        dTOTAL_COL_NEGO_PRICE = dTOTAL_COL_NEGO_PRICE + CDbl_EX(sTOTAL)
                        pData(DETAIL_CONST_TOTAL_NEGO_PRICE) = Format_Number(Trim$(sTOTAL), 2, True)
                     Else
                        dTOTAL_COL_NEGO_PRICE = dTOTAL_COL_NEGO_PRICE + CDbl_EX(sOFFER)
                        pData(DETAIL_CONST_TOTAL_NEGO_PRICE) = Format_Number(Trim$(sOFFER), 2, True)
                     End If
                     
                     pData(DETAIL_CONST_F122_ID) = gSASc.SASDGetValue(rcode, "F122_ID" & "[" & i & "]")
                     pData(DETAIL_CONST_SUPPLIER_ID) = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
                     pData(DETAIL_CONST_SUPPLIER_CODE) = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
                     pData(DETAIL_CONST_SUPPLIER_NAME) = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
                     
                     pData(DETAIL_CONST_VAT_TYPE) = gSASc.SASDGetValue(rcode, "VAT_TYPE" & "[" & i & "]")
                     pData(DETAIL_CONST_VATE_RATE) = gSASc.SASDGetValue(rcode, "VATE_RATE" & "[" & i & "]")
                     pData(DETAIL_CONST_PART_ID) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]")
                     pData(DETAIL_CONST_MAKE_ID) = gSASc.SASDGetValue(rcode, "MAKE_ID" & "[" & i & "]")
                     pData(DETAIL_CONST_MAKE_CODE) = gSASc.SASDGetValue(rcode, "MAKE_CODE" & "[" & i & "]")
                     
                     pData(DETAIL_CONST_MAKE_NAME) = gSASc.SASDGetValue(rcode, "MAKE_NAME" & "[" & i & "]")
                     pData(DETAIL_CONST_UNIT_ID) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]")
                     pData(DETAIL_CONST_UNIT_CODE) = gSASc.SASDGetValue(rcode, "UNIT_CODE" & "[" & i & "]")
                  
                     mCArray.Add pData
                  Next i
                  mCGridEx.Rebind
   
   '########### SERVICE
   ElseIf sREQ_TYPE = gFlagForRepair.Private Then
'                  rcode = gSASc.CallService("E6_LstF122_Service", pSASD, CALL_SERVICE_TIMEOUT)
'
'                  If rcode <= 0 Then
'                     gDetail = gSASc.GetLastError
'                     Call MsgBox(GetMsg(Load_Data_Fail), vbExclamation)
'                     GoTo BEFORE_EXIT
'                  End If
                  If Not CallService(gSASc, "E6_LstF122_Service", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
                  
                  'Check data
                  pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
                  pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
                  pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
                  If pCode <> 0 Then
                     Select Case val(pCode)
                        Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_DUPLICATE_DATA ' 1003
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_DATA_NOT_FOUND ' 1004
                           gDetail = pMsg
                           Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_INVALID_PRECONDITION ' 1005
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_INVALID_DATABASE ' 1006
                           gDetail = pMsg
                           Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
                           GoTo BEFORE_EXIT
                        Case RET_OVER_MAX_LIMIT_ROW ' 1007
                     End Select
                  End If
                  
                  mCArray.Clear
                  sData = gSASc.SASDGetValue(rcode, "ROWS")
                  RowCount = val(sData)
               
                  ReDim pData((SERVICE_CONST_COL_COUNT + 3) - 1) As String
                             
                  dTOTAL_COL_OFFER_PRICE = 0
                  dTOTAL_COL_NEGO_PRICE = 0
                  For i = 0 To RowCount - 1
                     pData(SERVICE_CONST_NO) = i + 1
                     pData(SERVICE_CONST_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]"), 0, True)
                     sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
                     
                     pData(SERVICE_CONST_UNIT) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]")
                     pData(SERVICE_CONST_DOH_NO) = Format_MachineEx(gSASc.SASDGetValue(rcode, "DOH_NO" & "[" & i & "]"))
                     
                     '################################# OFFER_PRICE #####################################
                     sTEMP = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
                     If Trim$(sTEMP) = "" Then
                        pData(SERVICE_CONST_OFFER_PRICE) = "0.00"
                     Else
                        pData(SERVICE_CONST_OFFER_PRICE) = Format_Number(Trim$(gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")), 2, True)
                     End If
                     'FIND TOTAL_OFFER_PRICE
                     If Trim$(sTEMP) = "0.00" Then
                        sTOTAL = "0.00"
                     Else
                        sTOTAL = CStr(CLng(sQUANTITY) * CDbl_EX(sTEMP))
                     End If
                     'FIND TOTAL_COL_OFFER_PRICE
                     dTOTAL_COL_OFFER_PRICE = dTOTAL_COL_OFFER_PRICE + CDbl_EX(sTOTAL)
                     'pData(SERVICE_CONST_TOTAL_OFFER_PRICE) = gSASc.SASDGetValue(rcode, "TOTAL_OFFER_PRICE" & "[" & i & "]")
                     pData(SERVICE_CONST_TOTAL_OFFER_PRICE) = Format_Number(Trim$(sTOTAL), 2, True)
                     sOFFER = Format_Number(Trim$(sTOTAL), 2, False)
                     
                     '################################# NEGO_PRICE #####################################
                     sNEGO0 = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
                     sNEGO1 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_1" & "[" & i & "]")
                     sNEGO2 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
                     Call FindMin(sNEGO0, sNEGO1, sNEGO2, sTEMP)
                     
                     pData(SERVICE_CONST_NEGO_PRICE) = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
                     pData(SERVICE_CONST_NEGO_PRICE_1) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_1" & "[" & i & "]")
                     pData(SERVICE_CONST_NEGO_PRICE_2) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
                     
                     pData(SERVICE_CONST_FINAL_NEGO_PRICE) = Format_Number(Trim$(sTEMP), 2, True)
                     
                     'FIND TOTAL_NEGO_PRICE
                     If Trim$(sTEMP) = "0.00" Then
                        sTOTAL = "0.00"
                     Else
                        sTOTAL = CStr(CLng(sQUANTITY) * CDbl_EX(sTEMP))
                     End If
                     'FIND TOTAL_COL_NEGO_PRICE
                     If sTOTAL <> "0.00" Then
                        dTOTAL_COL_NEGO_PRICE = dTOTAL_COL_NEGO_PRICE + CDbl_EX(sTOTAL)
                        pData(SERVICE_CONST_TOTAL_NEGO_PRICE) = Format_Number(Trim$(sTOTAL), 2, True)
                     Else
                        dTOTAL_COL_NEGO_PRICE = dTOTAL_COL_NEGO_PRICE + CDbl_EX(sOFFER)
                        pData(SERVICE_CONST_TOTAL_NEGO_PRICE) = Format_Number(Trim$(sOFFER), 2, True)
                     End If
                     pData(SERVICE_CONST_F122_ID) = gSASc.SASDGetValue(rcode, "F122_ID" & "[" & i & "]")
                     pData(SERVICE_CONST_SUPPLIER_ID) = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
                     pData(SERVICE_CONST_SUPPLIER_CODE) = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
                     pData(SERVICE_CONST_SUPPLIER_NAME) = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
                     pData(SERVICE_CONST_DESCRIPTION) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]")
                     pData(SERVICE_CONST_SERVICE_PRIVATE_ID) = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_ID" & "[" & i & "]")
                     pData(SERVICE_CONST_SEQ_NO) = gSASc.SASDGetValue(rcode, "SEQ_NO" & "[" & i & "]")
                  
                     mCArray.Add pData
                  Next i
                  mCGridEx.Rebind
   End If
'############################## End of call service #################################
   
   txtTOTAL_COL_OFFER_PRICE.Text = Format_Number(Trim$(CStr(dTOTAL_COL_OFFER_PRICE)), 2, True)
   txtTOTAL_COL_NEGO_PRICE.Text = Format_Number(Trim$(CStr(dTOTAL_COL_NEGO_PRICE)), 2, True)

   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Showdata")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
   
   
'   Call SetButton(Add)

End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call GetOld
   Call PreCondition
   Call SetButton(edit)
   Call Showdata
   blnCommit = True
   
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
   
   Call SetButton(edit)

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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft) 'DOH_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ", 4, jgexAlignRight) 'OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ (รวม) ", 4, jgexAlignRight) 'TOTAL_OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว", 4, jgexAlignRight) 'FINAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว (รวม) ", 4, jgexAlignRight) 'TOTAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE_1
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE_2
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F122_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_CODE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VATE_RATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_ID
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_CODE
   
   
   m_TotalWidth = 29

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(DETAIL_CONST_COL_COUNT + 3)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
'   mCArray.Clear
'   mCGridEx.DataClear

   lblData(0).Visible = True
   txtMake_code.Visible = True
   txtMake_name.Visible = True
   Label13.Visible = True
   txtPART_CODE.Visible = True
   txtPart_name.Visible = True
   lblData(1).Visible = False
   txtDESCRIPTION.Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub InitGrid_Service()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 4, jgexAlignCenter) 'NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 4, jgexAlignRight) 'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 6, jgexAlignLeft) 'UNIT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 12, jgexAlignCenter) 'DOH_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 16, jgexAlignLeft) 'DESCRIPTION
         
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ", 6, jgexAlignRight) 'OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ (รวม) ", 9, jgexAlignRight) 'TOTAL_OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว", 9, jgexAlignRight) 'FINAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว (รวม) ", 13, jgexAlignRight) 'TOTAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE_1
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE_2
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F122_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_CODE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VATE_RATE
      
   m_TotalWidth = 81

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(SERVICE_CONST_COL_COUNT + 3)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
'   mCArray.Clear
'   mCGridEx.DataClear

   lblData(0).Visible = False
   txtMake_code.Visible = False
   txtMake_name.Visible = False
   Label13.Visible = False
   txtPART_CODE.Visible = False
   txtPart_name.Visible = False
   lblData(1).Visible = True
   txtDESCRIPTION.Visible = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid_Service")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub grdData_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
'  Dim i As Integer
'
'  For i = 1 To 9
'      Values(i) = mavarData(i, RowIndex)
'  Next i
'
'End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        Case Initial
'            For Each obj In Me
'                If (TypeOf obj Is TextBox) Or (TypeOf obj Is Label) Or (TypeOf obj Is ComboBox) Then
'                    obj.Enabled = False
'                End If
'            Next
            
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = False
            cmdCancel.Enabled = False
            
            cmdAdd.Visible = True
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdExit.Visible = True
            
            If mStyle = "VIEW" Then
               cmdSave.Enabled = False
               cmdCancel.Enabled = False
               txtOFFER_PRICE.Enabled = False
               txtTOTAL_OFFER_PRICE.Enabled = False
               txtTOTAL_COL_OFFER_PRICE.Enabled = False
               txtNEGO_PRICE_1.Enabled = False
               txtNEGO_PRICE_2.Enabled = False
               txtTOTAL_NEGO_PRICE_1.Enabled = False
               txtTOTAL_NEGO_PRICE_2.Enabled = False
               txtTOTAL_COL_NEGO_PRICE.Enabled = False
               cmdEditGrid.Enabled = False
            End If
         
        Case Add
            
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True

            cmdAdd.Visible = True
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            
            If mStyle = "VIEW" Then
               cmdSave.Enabled = False
               cmdCancel.Enabled = False
               txtOFFER_PRICE.Enabled = False
               txtTOTAL_OFFER_PRICE.Enabled = False
               txtTOTAL_COL_OFFER_PRICE.Enabled = False
               txtNEGO_PRICE_1.Enabled = False
               txtNEGO_PRICE_2.Enabled = False
               txtTOTAL_NEGO_PRICE_1.Enabled = False
               txtTOTAL_NEGO_PRICE_2.Enabled = False
               txtTOTAL_COL_NEGO_PRICE.Enabled = False
               cmdEditGrid.Enabled = False
            End If
'
''            cboDomain.SetFocus
'            ClearField
'
        Case edit
'            For Each obj In Me
'                If (TypeOf obj Is TextBox) Or (TypeOf obj Is Label) Then
'                    obj.Enabled = True
'                End If
'            Next
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = False
            cmdCancel.Enabled = False
            'cmdEditGrid.Enabled = False
            
            cmdAdd.Visible = False
            cmdEdit.Visible = True
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
 '           cmdExit.Visible = False
 
            If mStyle = "VIEW" Then
               cmdSave.Enabled = False
               cmdCancel.Enabled = False
               txtOFFER_PRICE.Enabled = False
               txtTOTAL_OFFER_PRICE.Enabled = False
               txtTOTAL_COL_OFFER_PRICE.Enabled = False
               txtNEGO_PRICE_1.Enabled = False
               txtNEGO_PRICE_2.Enabled = False
               txtTOTAL_NEGO_PRICE_1.Enabled = False
               txtTOTAL_NEGO_PRICE_2.Enabled = False
               txtTOTAL_COL_NEGO_PRICE.Enabled = False
               cmdEditGrid.Enabled = False
            End If
        
        Case Else
            'MsgBox "NO CASE"

   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub ClearField()
Dim obj As control
On Error GoTo ErrHandle

   For Each obj In Me
       If (TypeOf obj Is textbox) Or (TypeOf obj Is ComboBox) Then
           obj.Text = ""
       End If
   Next
   
   Exit Sub
ErrHandle:
'   Call LogError(MODULE_NAME, "ClearField")
'   'MsgBox "Err in " & MODULE_NAME & ".ClearField", vbCritical, gTitle
'   If gErrDesc <> "" Then
'      MsgBox gErrDesc, vbCritical, gTitle
'      gErrDesc = ""
'   End If
End Sub

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle

   
   mTOTAL_COL_OFFER_PRICE = ChangeFormat(txtTOTAL_COL_OFFER_PRICE.Text)
   mTOTAL_COL_NEGO_PRICE = ChangeFormat(txtTOTAL_COL_NEGO_PRICE.Text)

'   Screen.MousePointer = m_lMousePointer
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   'Set frmEMSS604 = Nothing
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
Dim sTEMP As String
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
             
         'txtTOTAL_COL_OFFER_PRICE.Text = CStr(dTOTAL_COL_OFFER_PRICE)
         'txtTOTAL_COL_NEGO_PRICE.Text = CStr(dTOTAL_COL_NEGO_PRICE)
                  
         If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
               txtMake_code.Text = mCArray(grdData.row, DETAIL_CONST_MAKE_CODE)
               txtMake_name.Text = mCArray(grdData.row, DETAIL_CONST_MAKE_NAME)
               txtPART_CODE.Text = mCArray(grdData.row, DETAIL_CONST_PART_CODE)
               txtPart_name.Text = mCArray(grdData.row, DETAIL_CONST_PART_NAME)
               'txtQUANTITY.Text = ChangeFormat(mCArray(grdData.Row, DETAIL_CONST_QUANTITY))
               sTEMP = mCArray(grdData.row, DETAIL_CONST_QUANTITY)
               If sTEMP = "" Then
                  sTEMP = "0"
               End If
               txtQUANTITY.Text = Format_Number(sTEMP, 0, True)
               txtOFFER_PRICE.Text = ChangeFormat(mCArray(grdData.row, DETAIL_CONST_OFFER_PRICE))
               txtNEGO_PRICE_1.Text = ChangeFormat(mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1))
               txtNEGO_PRICE_2.Text = ChangeFormat(mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2))
         ElseIf mReq_type = gFlagForRepair.Private Then
               'txtQUANTITY.Text = ChangeFormat(mCArray(grdData.Row, SERVICE_CONST_QUANTITY))
               sTEMP = mCArray(grdData.row, SERVICE_CONST_QUANTITY)
               If sTEMP = "" Then
                  sTEMP = "0"
               End If
               txtQUANTITY.Text = Format_Number(sTEMP, 0, True)
               txtOFFER_PRICE.Text = ChangeFormat(mCArray(grdData.row, SERVICE_CONST_OFFER_PRICE))
               txtNEGO_PRICE_1.Text = ChangeFormat(mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1))
               txtNEGO_PRICE_2.Text = ChangeFormat(mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_2))
               txtDESCRIPTION.Text = mCArray(grdData.row, SERVICE_CONST_DESCRIPTION)
         End If
         
         If Trim$(txtOFFER_PRICE.Text) <> "" Then
            txtTOTAL_OFFER_PRICE.Text = ChangeFormat(CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtOFFER_PRICE.Text)))
         End If
         If Trim$(txtNEGO_PRICE_1.Text) <> "" Then
            txtTOTAL_NEGO_PRICE_1.Text = ChangeFormat(CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text)))
         End If
         If Trim$(txtNEGO_PRICE_2.Text) <> "" Then
            txtTOTAL_NEGO_PRICE_2.Text = ChangeFormat(CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_2.Text)))
         End If
         
         mF122_604.F122_R_ID = mF122_R_ID
         
         OLD_OFFER_PRICE = Trim$(txtOFFER_PRICE.Text)
         OLD_NEGO_PRICE_1 = Trim$(txtNEGO_PRICE_1.Text)
         OLD_NEGO_PRICE_2 = Trim$(txtNEGO_PRICE_2.Text)
         
      End If
   End If
   
   If txtOFFER_PRICE.Visible And txtOFFER_PRICE.Enabled Then
      mLock.UnlockUI
      txtOFFER_PRICE.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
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

   If Not MySaveClick Then
      GoTo BEFORE_EXIT
   End If

   
   cmdSave.Enabled = False
   cmdCancel.Enabled = False
   'cmdEditGrid.Enabled = False
   
   m_blnChoose = True
   blnCommit = True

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

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
   MySaveClick = False

   If Not ValidateData Then GoTo BEFORE_EXIT
   'Select Case iMode
      'Case edit
         If Not EditData Then
            GoTo BEFORE_EXIT
         End If
         Call Showdata
         iMode = Ready
   'End Select
   
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
      
   If Trim$(txtOFFER_PRICE.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "ราคาเสนอ หน่วยละ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtOFFER_PRICE.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function Check_Offer_price() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim tmpNumber As Double
Check_Offer_price = False

   If mStyle = "VIEW" Then
      Check_Offer_price = True
      GoTo BEFORE_EXIT
   End If
   haveZero = False
   If grdData.ItemCount > 0 Then
      For i = 1 To grdData.ItemCount
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
            tmpNumber = Format_Number(mCArray(i, DETAIL_CONST_OFFER_PRICE), 2, True)
            If tmpNumber = "0.00" Then
               haveZero = True
             End If
         ElseIf gCurrReq_Type = gFlagForRepair.Private Then
            tmpNumber = Format_Number(mCArray(i, SERVICE_CONST_OFFER_PRICE), 2, True)
            If tmpNumber = "0.00" Then
               haveZero = True
            End If
         End If
      Next i
   End If
   If haveZero Then
      If MsgBox("มีรายการที่ยังไม่ได้ระบุราคาเสนอ ต้องการยืนยันการแก้ไขราคาหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         mLock.UnlockUI
         txtOFFER_PRICE.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
Check_Offer_price = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Offer_price")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim lRows As Long
Dim i As Long
Dim sF122_ID As String
Dim sF122_R_ID As String
Dim sREQ_TYPE As String
Dim sTOTAL_AMOUNT_OFFER As String
Dim sTOTAL_AMOUNT_NEGO As String
Dim sUSER_NAME As String
Dim sPART_ID As String
Dim sOFFER_PRICE As String
Dim sNEGO_PRICE As String
Dim sNEGO_PRICE_1 As String
Dim sNEGO_PRICE_2 As String
Dim sDESCRIPTION As String
Dim sFLAG_ARREAR As String
Dim sSERVICE_PRIVATE_ID As String

'20/04/2548
Dim sTOT_AMOUNT_OFFER_NOVAT As String
Dim sTOT_AMOUNT_NEGO_NOVAT As String
Dim strTEMP As String
Dim strVAT_AMOUNT As String
'20/04/2548
   
   EditData = False
   
   If Not Check_Offer_price Then
      GoTo BEFORE_EXIT
   End If
      
   sF122_ID = mF122_ID
   sF122_R_ID = mF122_R_ID
   sREQ_TYPE = mReq_type
   '20/04/2548
   'sTOTAL_AMOUNT_OFFER = Format_Number(Trim$(txtTOTAL_COL_OFFER_PRICE.Text), 2, False)
   'sTOTAL_AMOUNT_NEGO = Format_Number(Trim$(txtTOTAL_COL_NEGO_PRICE.Text), 2, False)
   '20/04/2548
   sUSER_NAME = gUser.UserName
     
   '20/04/2548
   If mVAT_TYPE = "V" Then
      'CAL -
      strTEMP = Trim$(txtTOTAL_COL_OFFER_PRICE.Text)
      strTEMP = CStr((CDbl_EX(strTEMP) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))))
      sTOT_AMOUNT_OFFER_NOVAT = Format_Number(strTEMP, 2, False)
      strTEMP = Trim$(txtTOTAL_COL_NEGO_PRICE.Text)
      strTEMP = CStr((CDbl_EX(strTEMP) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))))
      sTOT_AMOUNT_NEGO_NOVAT = Format_Number(strTEMP, 2, False)
      '
      strTEMP = Trim$(txtTOTAL_COL_OFFER_PRICE.Text)
      sTOTAL_AMOUNT_OFFER = Format_Number(strTEMP, 2, False)
      strTEMP = Trim$(txtTOTAL_COL_NEGO_PRICE.Text)
      sTOTAL_AMOUNT_NEGO = Format_Number(strTEMP, 2, False)
   ElseIf mVAT_TYPE = "E" Then
      '
      strTEMP = Trim$(txtTOTAL_COL_OFFER_PRICE.Text)
      sTOT_AMOUNT_OFFER_NOVAT = Format_Number(strTEMP, 2, False)
      strTEMP = Trim$(txtTOTAL_COL_NEGO_PRICE.Text)
      sTOT_AMOUNT_NEGO_NOVAT = Format_Number(strTEMP, 2, False)
      'CAL +
      strTEMP = Trim$(txtTOTAL_COL_OFFER_PRICE.Text)
      strTEMP = CStr(CDbl_EX(strTEMP) + ((CDbl_EX(strTEMP) * CDbl_EX(Trim$(txtVAT.Text))) / 100))
      sTOTAL_AMOUNT_OFFER = Format_Number(strTEMP, 2, False)
      strTEMP = Trim$(txtTOTAL_COL_NEGO_PRICE.Text)
      strTEMP = CStr(CDbl_EX(strTEMP) + ((CDbl_EX(strTEMP) * CDbl_EX(Trim$(txtVAT.Text))) / 100))
      sTOTAL_AMOUNT_NEGO = Format_Number(strTEMP, 2, False)
   ElseIf mVAT_TYPE = "N" Then
      '
      strTEMP = Trim$(txtTOTAL_COL_OFFER_PRICE.Text)
      sTOT_AMOUNT_OFFER_NOVAT = Format_Number(strTEMP, 2, False)
      sTOTAL_AMOUNT_OFFER = Format_Number(strTEMP, 2, False)
      '
      strTEMP = Trim$(txtTOTAL_COL_NEGO_PRICE.Text)
      sTOT_AMOUNT_NEGO_NOVAT = Format_Number(strTEMP, 2, False)
      sTOTAL_AMOUNT_NEGO = Format_Number(strTEMP, 2, False)
      
   End If
   '20/04/2548
     
   pSASD = gSASc.SASDAlloc
   'INPUT HEADER
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_ID", sF122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_R_ID", sF122_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", sREQ_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_OFFER", Format_Number(sTOTAL_AMOUNT_OFFER, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NEGO", Format_Number(sTOTAL_AMOUNT_NEGO, 2, False)) Then GoTo BEFORE_EXIT
   '20/04/2548
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_OFFER_NOVAT", Format_Number(sTOT_AMOUNT_OFFER_NOVAT, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NEGO_NOVAT", Format_Number(sTOT_AMOUNT_NEGO_NOVAT, 2, False)) Then GoTo BEFORE_EXIT
   
   If mVAT_TYPE = "N" Then
      strVAT_AMOUNT = "0.00"
   Else
      strVAT_AMOUNT = Format_Number((CDbl_EX(sTOTAL_AMOUNT_OFFER) - CDbl_EX(sTOT_AMOUNT_OFFER_NOVAT)), 2, False)
   End If
   If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strVAT_AMOUNT) Then GoTo BEFORE_EXIT
   
   '20/04/2548
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   
   If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
            'INPUT_DETAIL
            lRows = 0
            For i = 1 To mCArray.ItemCount
               sPART_ID = Trim$(mCArray.data(i, DETAIL_CONST_PART_ID))
               If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, lRows) Then GoTo BEFORE_EXIT
               
               sOFFER_PRICE = Format_Number(Trim$(mCArray.data(i, DETAIL_CONST_OFFER_PRICE)), 2, False)
               'sOFFER_PRICE = Trim$(txtOFFER_PRICE.Text)
               If Not SASDAddVar_Array(gSASc, pSASD, "OFFER_PRICE", sOFFER_PRICE, lRows) Then GoTo BEFORE_EXIT
               
               sNEGO_PRICE = Format_Number(Trim$(mCArray.data(i, DETAIL_CONST_NEGO_PRICE)), 2, False)
               If Not SASDAddVar_Array(gSASc, pSASD, "NEGO_PRICE", sNEGO_PRICE, lRows) Then GoTo BEFORE_EXIT
               
               sNEGO_PRICE_1 = Format_Number(Trim$(mCArray.data(i, DETAIL_CONST_NEGO_PRICE_1)), 2, False)
               'sNEGO_PRICE_1 = Trim$(txtNEGO_PRICE_1.Text)
               If Not SASDAddVar_Array(gSASc, pSASD, "NEGO_PRICE_1", sNEGO_PRICE_1, lRows) Then GoTo BEFORE_EXIT
               
               sNEGO_PRICE_2 = Format_Number(Trim$(mCArray.data(i, DETAIL_CONST_NEGO_PRICE_2)), 2, False)
               'sNEGO_PRICE_2 = Trim$(txtNEGO_PRICE_2.Text)
               If Not SASDAddVar_Array(gSASc, pSASD, "NEGO_PRICE_2", sNEGO_PRICE_2, lRows) Then GoTo BEFORE_EXIT
               
               lRows = lRows + 1
            Next i
            If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_DETAIL", lRows) Then GoTo BEFORE_EXIT
   ElseIf mReq_type = gFlagForRepair.Private Then
            'INPUT_SERVICE
            lRows = 0
            For i = 1 To mCArray.ItemCount
               sDESCRIPTION = Trim$(mCArray.data(i, SERVICE_CONST_DESCRIPTION))
               If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, lRows) Then GoTo BEFORE_EXIT
               
               sOFFER_PRICE = Format_Number(Trim$(mCArray.data(i, SERVICE_CONST_OFFER_PRICE)), 2, False)
               'sOFFER_PRICE = Trim$(txtOFFER_PRICE.Text)
               If Not SASDAddVar_Array(gSASc, pSASD, "OFFER_PRICE", sOFFER_PRICE, lRows) Then GoTo BEFORE_EXIT
               
               sNEGO_PRICE = Format_Number(Trim$(mCArray.data(i, SERVICE_CONST_NEGO_PRICE)), 2, False)
               If Not SASDAddVar_Array(gSASc, pSASD, "NEGO_PRICE", sNEGO_PRICE, lRows) Then GoTo BEFORE_EXIT
               
               sNEGO_PRICE_1 = Format_Number(Trim$(mCArray.data(i, SERVICE_CONST_NEGO_PRICE_1)), 2, False)
               'sNEGO_PRICE_1 = Trim$(txtNEGO_PRICE_1.Text)
               If Not SASDAddVar_Array(gSASc, pSASD, "NEGO_PRICE_1", sNEGO_PRICE_1, lRows) Then GoTo BEFORE_EXIT
               
               sNEGO_PRICE_2 = Format_Number(Trim$(mCArray.data(i, SERVICE_CONST_NEGO_PRICE_2)), 2, False)
               'sNEGO_PRICE_2 = Trim$(txtNEGO_PRICE_2.Text)
               If Not SASDAddVar_Array(gSASc, pSASD, "NEGO_PRICE_2", sNEGO_PRICE_2, lRows) Then GoTo BEFORE_EXIT
               
               sSERVICE_PRIVATE_ID = mCArray.data(i, SERVICE_CONST_SERVICE_PRIVATE_ID)
               If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_ID", sSERVICE_PRIVATE_ID, lRows) Then GoTo BEFORE_EXIT
                  
               lRows = lRows + 1
            Next i
            If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_SERVICE", lRows) Then GoTo BEFORE_EXIT
   
   End If
   
   If haveZero Then
      sFLAG_ARREAR = "Y"
   Else
      sFLAG_ARREAR = "N"
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_ARREAR", sFLAG_ARREAR) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_UpdF122_Price", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If gSASc.SASDGetValue(lngOutCode, "UPDATE_USER") <> "" Then
      txtUpdate_User.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
      m_GET_UPDATE_USER = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   End If
   If gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME") <> "" Then
      txtUpdate_Datetime.Text = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
      m_GET_UPDATE_DATETIME = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
   End If

   EditData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Sub txtNEGO_PRICE_1_GotFocus()
On Error GoTo ErrHandle
   If txtNEGO_PRICE_1.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtNEGO_PRICE_1)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNEGO_PRICE_1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtNEGO_PRICE_1_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String
   
   If Trim$(txtNEGO_PRICE_1.Text) = "" Then
      txtTOTAL_NEGO_PRICE_1.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtNEGO_PRICE_1.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาต่อรอง หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtNEGO_PRICE_1.Enabled = True
      txtNEGO_PRICE_1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtNEGO_PRICE_1.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาต่อรอง หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtNEGO_PRICE_1.Enabled = True
      txtNEGO_PRICE_1.SetFocus
      GoTo BEFORE_EXIT
   End If

   txtNEGO_PRICE_1.Text = ChangeFormat(txtNEGO_PRICE_1.Text)

   If txtNEGO_PRICE_1.Text = "0.00" Then
         If txtNEGO_PRICE_2.Text = "0.00" Then
            txtTOTAL_NEGO_PRICE_1.Text = "0.00"
            txtNEGO_PRICE_1.Text = "0.00"
            txtTOTAL_NEGO_PRICE_2.Text = "0.00"
            txtNEGO_PRICE_2.Text = "0.00"
            Call ChangeData("NEGO_PRICE_2")
            Call ChangeData("NEGO_PRICE_1")
            GoTo BEFORE_EXIT
         Else 'txtNEGO_PRICE_2.Text <> "0.00"
            txtTOTAL_NEGO_PRICE_1.Text = "0.00"
            txtNEGO_PRICE_1.Text = "0.00"
            Call MsgBox(GetMsg(Missing_Data, " ราคาต่อรอง"), vbExclamation, MSG_TITLE_EXCLAMATION)
            txtTOTAL_NEGO_PRICE_2.Text = "0.00"
            txtNEGO_PRICE_2.Text = "0.00"
            Call ChangeData("NEGO_PRICE_2")
            Call ChangeData("NEGO_PRICE_1")
            mLock.UnlockUI
            txtNEGO_PRICE_1.SetFocus
            GoTo BEFORE_EXIT
         End If
   Else
      Call ChangeData_Text("NEGO_PRICE_1")
      GoTo BEFORE_EXIT
   End If
   
   
   
   OLD_NEGO_PRICE_1 = txtNEGO_PRICE_1.Text
   
      
'      If Not cmdEditGrid.Enabled Then
'         cmdEditGrid.Enabled = cBoolTag(cmdEditGrid.Tag)
'      End If
      
   'End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNEGO_PRICE_1_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNEGO_PRICE_2_GotFocus()
On Error GoTo ErrHandle
    If txtNEGO_PRICE_2.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtNEGO_PRICE_2)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNEGO_PRICE_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNEGO_PRICE_2_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String
     
   If Trim$(txtNEGO_PRICE_2.Text) = "" Then
      txtTOTAL_NEGO_PRICE_2.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   
   If Not IsNumeric(txtNEGO_PRICE_2.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาต่อรอง ครั้งที่ 2 หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtNEGO_PRICE_2.Enabled = True
      txtNEGO_PRICE_2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtNEGO_PRICE_2.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาต่อรอง ครั้งที่ 2 หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtNEGO_PRICE_2.Enabled = True
      txtNEGO_PRICE_2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtNEGO_PRICE_2.Text = ChangeFormat(txtNEGO_PRICE_2.Text)

   If txtNEGO_PRICE_2.Text = "0.00" Then
         If txtNEGO_PRICE_1.Text = "0.00" Then
            txtTOTAL_NEGO_PRICE_1.Text = "0.00"
            txtNEGO_PRICE_1.Text = "0.00"
            txtTOTAL_NEGO_PRICE_2.Text = "0.00"
            txtNEGO_PRICE_2.Text = "0.00"
            Call ChangeData("NEGO_PRICE_2")
            Call ChangeData("NEGO_PRICE_1")
            GoTo BEFORE_EXIT
         Else 'txtNEGO_PRICE_1.Text <> "0.00"
            txtTOTAL_NEGO_PRICE_2.Text = "0.00"
            txtNEGO_PRICE_2.Text = "0.00"
            Call ChangeData("NEGO_PRICE_2")
            'Call ChangeData("NEGO_PRICE_1")
            GoTo BEFORE_EXIT
         End If
   ElseIf txtNEGO_PRICE_1.Text = "0.00" Then
            txtTOTAL_NEGO_PRICE_1.Text = "0.00"
            txtNEGO_PRICE_1.Text = "0.00"
            txtNEGO_PRICE_2.Text = "0.00"
            If txtTOTAL_NEGO_PRICE_2.Text = "0.00" Then
               Call MsgBox(GetMsg(Missing_Data, " ราคาต่อรอง"), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtNEGO_PRICE_1.SetFocus
            End If
            txtTOTAL_NEGO_PRICE_2.Text = "0.00"
            Call ChangeData("NEGO_PRICE_2")
            Call ChangeData("NEGO_PRICE_1")
            
            GoTo BEFORE_EXIT
   Else
      Call ChangeData_Text("NEGO_PRICE_2")
      GoTo BEFORE_EXIT
   End If
   
   OLD_NEGO_PRICE_1 = txtNEGO_PRICE_1.Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNEGO_PRICE_2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtOFFER_PRICE_GotFocus()
On Error GoTo ErrHandle
   If txtOFFER_PRICE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtOFFER_PRICE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOFFER_PRICE_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOFFER_PRICE_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String
   

   If Trim$(txtOFFER_PRICE.Text) = "" Then
      txtTOTAL_OFFER_PRICE.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If txtOFFER_PRICE.Text = "" Then
      txtOFFER_PRICE.Text = "0"
      txtOFFER_PRICE.Text = Format_Number(Trim$(txtOFFER_PRICE.Text), 2, True)
   End If

'   If Not IsNumeric(Trim$(txtOFFER_PRICE.Text)) Then
'      Call MsgBox(GetMsg(Invalid_Data, Label14.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtOFFER_PRICE.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Not IsNumeric(txtOFFER_PRICE.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาเสนอ หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtOFFER_PRICE.Enabled = True
      txtOFFER_PRICE.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtOFFER_PRICE.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาเสนอ หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtOFFER_PRICE.Enabled = True
      txtOFFER_PRICE.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If txtOFFER_PRICE.Text <> OLD_OFFER_PRICE Then
      txtOFFER_PRICE.Text = Format_Number(Trim$(txtOFFER_PRICE.Text), 2, True)
      OLD_OFFER_PRICE = txtOFFER_PRICE.Text
      Call ChangeData_Text("OFFER_PRICE")
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOFFER_PRICE_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChangeData(sName As String)
On Error GoTo ErrHandle
Dim RowCount As Long
Dim i As Long
Dim dtotal As Double
Dim strTEMP As String

If mStyle = "VIEW" Then
   GoTo BEFORE_EXIT
End If

  strTEMP = Trim$(txtOFFER_PRICE.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT

  strTEMP = Trim$(txtNEGO_PRICE_1.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT
  
  strTEMP = Trim$(txtNEGO_PRICE_2.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT

   Select Case sName
      Case "OFFER_PRICE"
         'If Trim$(txtOFFER_PRICE.Text) <> "0.00" Then
         
            If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
               mCArray(grdData.row, DETAIL_CONST_OFFER_PRICE) = txtOFFER_PRICE.Text
               txtTOTAL_OFFER_PRICE.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtOFFER_PRICE.Text))
               txtTOTAL_OFFER_PRICE.Text = Format_Number(Trim$(txtTOTAL_OFFER_PRICE.Text), 2, True)
               mCArray(grdData.row, DETAIL_CONST_TOTAL_OFFER_PRICE) = txtTOTAL_OFFER_PRICE.Text
            Else
               mCArray(grdData.row, SERVICE_CONST_OFFER_PRICE) = txtOFFER_PRICE.Text
               txtTOTAL_OFFER_PRICE.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtOFFER_PRICE.Text))
               txtTOTAL_OFFER_PRICE.Text = Format_Number(Trim$(txtTOTAL_OFFER_PRICE.Text), 2, True)
               mCArray(grdData.row, SERVICE_CONST_TOTAL_OFFER_PRICE) = txtTOTAL_OFFER_PRICE.Text
            End If
            
'            mCGridEx.Rebind
'            dtotal = 0
'            Rowcount = grdData.Rowcount
'            For i = 1 To Rowcount
'               dtotal = dtotal + CDbl_EX(mCArray(i, CONST_TOTAL_OFFER_PRICE))
'            Next
'            txtTOTAL_COL_OFFER_PRICE.Text = CStr(dtotal)
                     
         'End If
      Case "NEGO_PRICE_1"
         If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
                        
            If Trim$(txtNEGO_PRICE_2.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                     
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                 End If
                  
             End If
         ElseIf Trim$(txtNEGO_PRICE_1.Text) = "0.00" Then
            If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = "0.00"
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = "0.00"
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                 End If
         End If
         
      Case "NEGO_PRICE_2"
         If Trim$(txtNEGO_PRICE_2.Text) <> "0.00" Then
            
            If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2) = txtNEGO_PRICE_2.Text
                     txtTOTAL_NEGO_PRICE_2.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_2.Text))
                     txtTOTAL_NEGO_PRICE_2.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_2.Text), 2, True)
                     
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_2) = txtNEGO_PRICE_2.Text
                     txtTOTAL_NEGO_PRICE_2.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_2.Text))
                     txtTOTAL_NEGO_PRICE_2.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_2.Text), 2, True)
                     
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                     
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_2.Text = "0.00"
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = "0.00"
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = "0.00"
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                 End If
                  
             End If
            
            
       ElseIf Trim$(txtNEGO_PRICE_2.Text) = "0.00" Then
            
            
            If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                     
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = "0.00"
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = "0.00"
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                 End If
                  
             End If
            
            
         End If
      
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ChangeData_Text(sName As String)
On Error GoTo ErrHandle
Dim RowCount As Long
Dim i As Long
Dim dtotal As Double
Dim strTEMP As String

If mStyle = "VIEW" Then
   GoTo BEFORE_EXIT
End If

  strTEMP = Trim$(txtOFFER_PRICE.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT

  strTEMP = Trim$(txtNEGO_PRICE_1.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT
  
  strTEMP = Trim$(txtNEGO_PRICE_2.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT

   Select Case sName
      Case "OFFER_PRICE"
                  
            If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
               txtTOTAL_OFFER_PRICE.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtOFFER_PRICE.Text))
               txtTOTAL_OFFER_PRICE.Text = Format_Number(Trim$(txtTOTAL_OFFER_PRICE.Text), 2, True)
            Else
               txtTOTAL_OFFER_PRICE.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtOFFER_PRICE.Text))
               txtTOTAL_OFFER_PRICE.Text = Format_Number(Trim$(txtTOTAL_OFFER_PRICE.Text), 2, True)
            End If
            
      Case "NEGO_PRICE_1"
         If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
                        
            If Trim$(txtNEGO_PRICE_2.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                  Else
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                  Else
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                 End If
                  
             End If
         ElseIf Trim$(txtNEGO_PRICE_1.Text) = "0.00" Then
            If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                txtTOTAL_NEGO_PRICE_1.Text = "0.00"
             Else
                txtTOTAL_NEGO_PRICE_1.Text = "0.00"
            End If
         End If
         
      Case "NEGO_PRICE_2"
         If Trim$(txtNEGO_PRICE_2.Text) <> "0.00" Then
            
            If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     txtTOTAL_NEGO_PRICE_2.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_2.Text))
                     txtTOTAL_NEGO_PRICE_2.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_2.Text), 2, True)
                  Else
                     txtTOTAL_NEGO_PRICE_2.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_2.Text))
                     txtTOTAL_NEGO_PRICE_2.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_2.Text), 2, True)
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     txtTOTAL_NEGO_PRICE_2.Text = "0.00"
                  Else
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                 End If
                  
             End If
            
            
       ElseIf Trim$(txtNEGO_PRICE_2.Text) = "0.00" Then
            
            
            If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                  Else
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                  Else
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                 End If
                  
             End If
            
            
         End If
      
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeData_Text")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ChangeData_Grid(sName As String)
On Error GoTo ErrHandle
Dim RowCount As Long
Dim i As Long
Dim dtotal As Double
Dim strTEMP As String
Dim str_OFFER_PRICE As String
Dim str_NEGO_PRICE_1 As String
Dim str_NEGO_PRICE_2 As String

If mStyle = "VIEW" Then
   GoTo BEFORE_EXIT
End If

  strTEMP = Trim$(txtOFFER_PRICE.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT

  strTEMP = Trim$(txtNEGO_PRICE_1.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT
  
  strTEMP = Trim$(txtNEGO_PRICE_2.Text)
  strTEMP = Format_Number(strTEMP, 2, True)
  If Len(Trim$(strTEMP)) > 12 Then GoTo BEFORE_EXIT

   Select Case sName
      Case "OFFER_PRICE"
         
            If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
               mCArray(grdData.row, DETAIL_CONST_OFFER_PRICE) = txtOFFER_PRICE.Text
               txtTOTAL_OFFER_PRICE.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtOFFER_PRICE.Text))
               txtTOTAL_OFFER_PRICE.Text = Format_Number(Trim$(txtTOTAL_OFFER_PRICE.Text), 2, True)
               mCArray(grdData.row, DETAIL_CONST_TOTAL_OFFER_PRICE) = txtTOTAL_OFFER_PRICE.Text
            Else
               mCArray(grdData.row, SERVICE_CONST_OFFER_PRICE) = txtOFFER_PRICE.Text
               txtTOTAL_OFFER_PRICE.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtOFFER_PRICE.Text))
               txtTOTAL_OFFER_PRICE.Text = Format_Number(Trim$(txtTOTAL_OFFER_PRICE.Text), 2, True)
               mCArray(grdData.row, SERVICE_CONST_TOTAL_OFFER_PRICE) = txtTOTAL_OFFER_PRICE.Text
            End If

      Case "NEGO_PRICE_1"
         If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
                        
            If Trim$(txtNEGO_PRICE_2.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                     
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                 End If
                  
             End If
         ElseIf Trim$(txtNEGO_PRICE_1.Text) = "0.00" Then
                 If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = "0.00"
                     'mCArray(grdData.Row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     
                     'MODIFIED 28/06/04
                     If Trim$(txtTOTAL_OFFER_PRICE.Text) <> "" And Trim$(txtTOTAL_OFFER_PRICE.Text) <> "0.00" Then
                        mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_OFFER_PRICE.Text
                     Else
                        mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     End If
                     'END OF MODIFIED 28/06/04
                 Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = "0.00"
                     'mCArray(grdData.Row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     
                     'MODIFIED 28/06/04
                     If Trim$(txtTOTAL_OFFER_PRICE.Text) <> "" And Trim$(txtTOTAL_OFFER_PRICE.Text) <> "0.00" Then
                        mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_OFFER_PRICE.Text
                     Else
                        mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     End If
                     'END OF MODIFIED 28/06/04
                 End If
         End If
         
      Case "NEGO_PRICE_2"
         If Trim$(txtNEGO_PRICE_2.Text) <> "0.00" Then
            
            If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2) = txtNEGO_PRICE_2.Text
                     txtTOTAL_NEGO_PRICE_2.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_2.Text))
                     txtTOTAL_NEGO_PRICE_2.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_2.Text), 2, True)
                     
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_2) = txtNEGO_PRICE_2.Text
                     txtTOTAL_NEGO_PRICE_2.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_2.Text))
                     txtTOTAL_NEGO_PRICE_2.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_2.Text), 2, True)
                     
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_2.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_2.Text
                     
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_2.Text = "0.00"
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = "0.00"
                     'mCArray(grdData.Row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     
                     'MODIFIED 28/06/04
                     If Trim$(txtTOTAL_OFFER_PRICE.Text) <> "" And Trim$(txtTOTAL_OFFER_PRICE.Text) <> "0.00" Then
                        mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_OFFER_PRICE.Text
                     Else
                        mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     End If
                     'END OF MODIFIED 28/06/04
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = "0.00"
                     'mCArray(grdData.Row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     
                     'MODIFIED 28/06/04
                     If Trim$(txtTOTAL_OFFER_PRICE.Text) <> "" And Trim$(txtTOTAL_OFFER_PRICE.Text) <> "0.00" Then
                        mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_OFFER_PRICE.Text
                     Else
                        mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     End If
                     'END OF MODIFIED 28/06/04
                 End If
                  
             End If
            
            
       ElseIf Trim$(txtNEGO_PRICE_2.Text) = "0.00" Then
            
            
            If Trim$(txtNEGO_PRICE_1.Text) <> "0.00" Then
            
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_1) = txtNEGO_PRICE_1.Text
                     txtTOTAL_NEGO_PRICE_1.Text = CStr(CLng(txtQUANTITY.Text) * CDbl_EX(txtNEGO_PRICE_1.Text))
                     txtTOTAL_NEGO_PRICE_1.Text = Format_Number(Trim$(txtTOTAL_NEGO_PRICE_1.Text), 2, True)
                     
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtNEGO_PRICE_1.Text
                     mCArray(grdData.row, SERVICE_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_NEGO_PRICE_1.Text
                     
                  End If
                  
             Else
             
                  If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
                     mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                      
                     mCArray(grdData.row, DETAIL_CONST_FINAL_NEGO_PRICE) = "0.00"
                     'mCArray(grdData.Row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     
                     'MODIFIED 28/06/04
                     If Trim$(txtTOTAL_OFFER_PRICE.Text) <> "" And Trim$(txtTOTAL_OFFER_PRICE.Text) <> "0.00" Then
                        mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = txtTOTAL_OFFER_PRICE.Text
                     Else
                        mCArray(grdData.row, DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     End If
                     'END OF MODIFIED 28/06/04
                  Else
                     mCArray(grdData.row, SERVICE_CONST_NEGO_PRICE_2) = "0.00"
                     txtTOTAL_NEGO_PRICE_1.Text = "0.00"
                        
                     mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = "0.00"
                     'mCArray(grdData.Row, SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
                     
                     'MODIFIED 28/06/04
                     If Trim$(txtTOTAL_OFFER_PRICE.Text) <> "" And Trim$(txtTOTAL_OFFER_PRICE.Text) <> "0.00" Then
                        mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = txtTOTAL_OFFER_PRICE.Text
                     Else
                        mCArray(grdData.row, SERVICE_CONST_FINAL_NEGO_PRICE) = "0.00"
                     End If
                     'END OF MODIFIED 28/06/04
                 End If
                  
             End If
            mCArray(grdData.row, DETAIL_CONST_NEGO_PRICE_2) = "0.00"
            
         End If
      
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeData_Grid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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


Private Function ChangeFormat(str As String) As String
On Error GoTo ErrHandle

   If Trim$(str) = "" Then
      ChangeFormat = "0.00"
   ElseIf Trim$(str) = "0" Then
      ChangeFormat = "0.00"
   Else
      ChangeFormat = Format_Number(Trim$(str), 2, True)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub SaveOld()
On Error GoTo ErrHandle

   OldmskBid_Time = mskBid_Time.Text
   OldtxtDate = txtDate(0).Text
   OldtxtF122_no = txtF122_no.Text
   OldtxtMAKE_CODE = txtMake_code.Text
   OldtxtMAKE_NAME = txtMake_name.Text
   OldtxtNEGO_PRICE_1 = txtNEGO_PRICE_1.Text
   OldtxtNEGO_PRICE_2 = txtNEGO_PRICE_2.Text
   OldtxtOFFER_PRICE = txtOFFER_PRICE.Text
   OldtxtPART_CODE = txtPART_CODE.Text
   OldtxtPART_NAME = txtPart_name.Text
   OldtxtQUANTITY = txtQUANTITY.Text
   OldtxtRef_101 = txtRef_101.Text
   OldtxtRemark = txtRemark.Text
   OldtxtSuppiler_name = txtSuppiler_name.Text
   OldtxtSuppiler_no = txtSuppiler_no.Text
   OldtxtTOTAL_COL_NEGO_PRICE = txtTOTAL_COL_NEGO_PRICE.Text
   OldtxtTOTAL_COL_OFFER_PRICE = txtTOTAL_COL_OFFER_PRICE.Text
   OldtxtTOTAL_NEGO_PRICE_1 = txtTOTAL_NEGO_PRICE_1.Text
   OldtxtTOTAL_NEGO_PRICE_2 = txtTOTAL_NEGO_PRICE_2.Text
   OldtxtTOTAL_OFFER_PRICE = txtTOTAL_OFFER_PRICE.Text
   OldtxtVAT = txtVAT.Text
   OldtxtDESCRIPTION = txtDESCRIPTION.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld()
On Error GoTo ErrHandle

   mskBid_Time.Text = OldmskBid_Time
   txtDate(0).Text = OldtxtDate
   txtF122_no.Text = OldtxtF122_no
   txtMake_code.Text = OldtxtMAKE_CODE
   txtMake_name.Text = OldtxtMAKE_NAME
   txtNEGO_PRICE_1.Text = OldtxtNEGO_PRICE_1
   txtNEGO_PRICE_2.Text = OldtxtNEGO_PRICE_2
   txtOFFER_PRICE.Text = OldtxtOFFER_PRICE
   txtPART_CODE.Text = OldtxtPART_CODE
   txtPart_name.Text = OldtxtPART_NAME
   txtQUANTITY.Text = OldtxtQUANTITY
   txtRef_101.Text = OldtxtRef_101
   txtRemark.Text = OldtxtRemark
   txtSuppiler_name.Text = OldtxtSuppiler_name
   txtSuppiler_no.Text = OldtxtSuppiler_no
   txtTOTAL_COL_NEGO_PRICE.Text = OldtxtTOTAL_COL_NEGO_PRICE
   txtTOTAL_COL_OFFER_PRICE.Text = OldtxtTOTAL_COL_OFFER_PRICE
   txtTOTAL_NEGO_PRICE_1.Text = OldtxtTOTAL_NEGO_PRICE_1
   txtTOTAL_NEGO_PRICE_2.Text = OldtxtTOTAL_NEGO_PRICE_2
   txtTOTAL_OFFER_PRICE.Text = OldtxtTOTAL_OFFER_PRICE
   txtVAT.Text = OldtxtVAT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub PreCondition()
On Error GoTo ErrHandle
   
   If mReq_type = gFlagForRepair.Repair Or mReq_type = gFlagForRepair.Stock Then
      Call InitGrid
   ElseIf mReq_type = gFlagForRepair.Private Then
      Call InitGrid_Service
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreCondition")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CDbl_EX(strTEMP As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTEMP) = "" Then
      CDbl_EX = "0.00"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTEMP)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


