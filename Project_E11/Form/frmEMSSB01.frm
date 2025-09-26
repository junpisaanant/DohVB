VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB01 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7320
   ClientLeft      =   120
   ClientTop       =   2130
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7320
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   43
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1290
      TabIndex        =   44
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2520
      TabIndex        =   45
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9225
      TabIndex        =   49
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3765
      TabIndex        =   46
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5010
      TabIndex        =   47
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10470
      TabIndex        =   48
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10470
      TabIndex        =   50
      Top             =   6690
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายการครุภัณฑ์สำนักงาน"
      Height          =   4200
      Left            =   90
      TabIndex        =   28
      Top             =   2010
      Width           =   11595
      Begin VB.CommandButton cmdSave_List 
         Caption         =   "บันทึกรายการ"
         Height          =   345
         Index           =   1
         Left            =   10080
         TabIndex        =   41
         Top             =   2700
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel_List 
         Caption         =   "ยกเลิกรายการ"
         Height          =   345
         Index           =   1
         Left            =   10080
         TabIndex        =   42
         Top             =   3105
         Width           =   1335
      End
      Begin VB.PictureBox Picture2 
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   88
         Top             =   0
         Width           =   0
      End
      Begin VB.CommandButton cmdEdit_List 
         Caption         =   "แก้ไขรายการ"
         Height          =   345
         Index           =   1
         Left            =   10065
         TabIndex        =   39
         Top             =   3105
         Width           =   1335
      End
      Begin VB.CommandButton cmdAssetOffEq 
         Caption         =   "..."
         Height          =   310
         Left            =   2250
         TabIndex        =   31
         Top             =   2685
         Width           =   345
      End
      Begin VB.CommandButton cmdAdd_List 
         Caption         =   "เพิ่มรายการ"
         Height          =   345
         Index           =   1
         Left            =   10065
         TabIndex        =   38
         Top             =   2700
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete_List 
         Caption         =   "ลบรายการ"
         Height          =   345
         Index           =   1
         Left            =   10065
         TabIndex        =   40
         Top             =   3510
         Width           =   1335
      End
      Begin VB.CommandButton cmdUnit 
         Caption         =   "..."
         Height          =   310
         Index           =   1
         Left            =   3840
         TabIndex        =   35
         Top             =   3765
         Width           =   345
      End
      Begin EMS.SmartTextBox txtUnitName 
         Height          =   315
         Index           =   1
         Left            =   4210
         TabIndex        =   85
         TabStop         =   0   'False
         Top             =   3765
         Width           =   2205
         _ExtentX        =   3889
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
      Begin EMS.SmartTextBox txtUnitCode 
         Height          =   315
         Index           =   1
         Left            =   3270
         TabIndex        =   34
         Top             =   3765
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtInventory 
         Height          =   315
         Index           =   1
         Left            =   1680
         TabIndex        =   32
         Top             =   3405
         Width           =   4740
         _ExtentX        =   8361
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtQuantity 
         Height          =   315
         Index           =   1
         Left            =   1680
         TabIndex        =   33
         Top             =   3765
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPrice_eva 
         Height          =   315
         Index           =   1
         Left            =   8265
         TabIndex        =   36
         Top             =   2685
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtTotPrice_eva 
         Height          =   315
         Index           =   1
         Left            =   8265
         TabIndex        =   86
         TabStop         =   0   'False
         Top             =   3045
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   2
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtPrice 
         Height          =   315
         Index           =   1
         Left            =   8265
         TabIndex        =   37
         Top             =   3405
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtTotPrice 
         Height          =   315
         Index           =   1
         Left            =   8265
         TabIndex        =   87
         TabStop         =   0   'False
         Top             =   3765
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   2
         MaxLength       =   16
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
      Begin GridEX20.GridEX grdData2 
         Height          =   2295
         Left            =   135
         TabIndex        =   29
         Top             =   240
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   4048
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   2
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSSB01.frx":0000
         FormatStyle(2)  =   "frmEMSSB01.frx":015C
         FormatStyle(3)  =   "frmEMSSB01.frx":020C
         FormatStyle(4)  =   "frmEMSSB01.frx":02C0
         FormatStyle(5)  =   "frmEMSSB01.frx":0398
         FormatStyle(6)  =   "frmEMSSB01.frx":0450
         FormatStyle(7)  =   "frmEMSSB01.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB01.frx":0550
      End
      Begin EMS.SmartTextBox txtAssetOffEqName 
         Height          =   315
         Left            =   2625
         TabIndex        =   89
         TabStop         =   0   'False
         Top             =   2685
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
      Begin EMS.SmartTextBox txtAssetOffEqCode 
         Height          =   315
         Left            =   1680
         TabIndex        =   30
         Top             =   2685
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   3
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
         Left            =   1680
         TabIndex        =   99
         TabStop         =   0   'False
         Top             =   3045
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   9999999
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
      Begin EMS.SmartTextBox txtOffEqTypeName 
         Height          =   315
         Left            =   2250
         TabIndex        =   100
         TabStop         =   0   'False
         Top             =   3045
         Width           =   4170
         _ExtentX        =   7355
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
      Begin VB.Label Label33 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   98
         Top             =   3045
         Width           =   1500
      End
      Begin VB.Label Label32 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาจริง หน่วยละ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6750
         TabIndex        =   97
         Top             =   3410
         Width           =   1455
      End
      Begin VB.Label Label31 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาประมาณ หน่วยละ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6630
         TabIndex        =   96
         Top             =   2690
         Width           =   1575
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1095
         TabIndex        =   95
         Top             =   3770
         Width           =   495
      End
      Begin VB.Label lblAssetOffEqCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสครุภัณฑ์สำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   94
         Top             =   2690
         Width           =   1500
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รายการสิ่งของ"
         Height          =   195
         Left            =   600
         TabIndex        =   93
         Top             =   3410
         Width           =   1005
      End
      Begin VB.Label lblUnitCode 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2580
         TabIndex        =   92
         Top             =   3770
         Width           =   645
      End
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาประมาณ รวม"
         Height          =   225
         Left            =   6840
         TabIndex        =   91
         Top             =   3045
         Width           =   1365
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาจริง รวม"
         Height          =   195
         Left            =   6840
         TabIndex        =   90
         Top             =   3770
         Width           =   1365
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การเบิกของข้ามศูนย์เครื่องจักรกล (พ. 20)"
      Height          =   6645
      Left            =   30
      TabIndex        =   51
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   2055
         Left            =   60
         TabIndex        =   57
         Top             =   -50
         Width           =   11595
         Begin VB.ComboBox cboTypeUtensils 
            Height          =   315
            Left            =   3840
            TabIndex        =   4
            Top             =   555
            Width           =   1815
         End
         Begin EMS.SmartTextBox txtConsignAddr 
            Height          =   315
            Left            =   6820
            TabIndex        =   8
            Top             =   555
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7960
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   1650
            Width           =   375
         End
         Begin EMS.ComboSelect cboApprName 
            Height          =   315
            Left            =   6820
            TabIndex        =   9
            Top             =   930
            Width           =   3345
            _ExtentX        =   5900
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
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3315
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   180
            Width           =   345
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2190
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   555
            Width           =   375
         End
         Begin EMS.SmartTextBox txtInFrom 
            Height          =   315
            Left            =   1050
            TabIndex        =   6
            Top             =   1290
            Width           =   4590
            _ExtentX        =   8096
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtF020_no 
            Height          =   315
            Left            =   1050
            TabIndex        =   0
            Top             =   180
            Width           =   2235
            _ExtentX        =   3942
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtApprPos 
            Height          =   315
            Left            =   6820
            TabIndex        =   10
            Top             =   1290
            Width           =   3315
            _ExtentX        =   5847
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1050
            TabIndex        =   2
            Top             =   555
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtFrom_org_name 
            Height          =   315
            Left            =   1050
            TabIndex        =   5
            Top             =   930
            Width           =   4590
            _ExtentX        =   8096
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtTambon 
            Height          =   315
            Left            =   6820
            TabIndex        =   7
            Top             =   180
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   6820
            TabIndex        =   11
            Top             =   1650
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สถานที่ส่งของ"
            Height          =   195
            Left            =   5800
            TabIndex        =   84
            Top             =   560
            Width           =   945
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6010
            TabIndex        =   78
            Top             =   1650
            Width           =   735
         End
         Begin VB.Label lblstatus 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ: ตรวจรับจากการซื้อแล้ว"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   8640
            TabIndex        =   77
            Top             =   1650
            Width           =   2160
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6010
            TabIndex        =   76
            Top             =   1290
            Width           =   735
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เพื่อใช้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6240
            TabIndex        =   73
            Top             =   180
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   570
            TabIndex        =   72
            Top             =   930
            Width           =   375
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ใบเบิกเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   90
            TabIndex        =   62
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   61
            Top             =   560
            Width           =   495
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทสิ่งของ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2760
            TabIndex        =   60
            Top             =   560
            Width           =   975
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เรียน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   59
            Top             =   1290
            Width           =   765
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติจัดหา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5770
            TabIndex        =   58
            Top             =   930
            Width           =   975
         End
      End
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9825
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14936298
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtUserModify 
         Height          =   315
         Left            =   6495
         TabIndex        =   64
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtDateCreate 
         Height          =   315
         Left            =   3705
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14936298
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtUserCreate 
         Height          =   315
         Left            =   570
         TabIndex        =   66
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   16777215
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายการครุภัณฑ์เครื่องจักรกล"
         Height          =   4200
         Left            =   60
         TabIndex        =   13
         Top             =   2010
         Width           =   11595
         Begin VB.CommandButton cmdCancel_List 
            Caption         =   "ยกเลิกรายการ"
            Height          =   345
            Index           =   0
            Left            =   10080
            TabIndex        =   27
            Top             =   3105
            Width           =   1335
         End
         Begin VB.CommandButton cmdSave_List 
            Caption         =   "บันทึกรายการ"
            Height          =   345
            Index           =   0
            Left            =   10080
            TabIndex        =   26
            Top             =   2700
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Index           =   0
            Left            =   4210
            TabIndex        =   83
            TabStop         =   0   'False
            Top             =   3405
            Width           =   2205
            _ExtentX        =   3889
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.CommandButton cmdUnit 
            Caption         =   "..."
            Height          =   310
            Index           =   0
            Left            =   3840
            TabIndex        =   20
            Top             =   3405
            Width           =   345
         End
         Begin EMS.SmartTextBox txtUnitCode 
            Height          =   315
            Index           =   0
            Left            =   3300
            TabIndex        =   19
            Top             =   3405
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   3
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
         Begin VB.CommandButton cmdDelete_List 
            Caption         =   "ลบรายการ"
            Height          =   345
            Index           =   0
            Left            =   10065
            TabIndex        =   25
            Top             =   3510
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd_List 
            Caption         =   "เพิ่มรายการ"
            Height          =   345
            Index           =   0
            Left            =   10065
            TabIndex        =   23
            Top             =   2700
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtInventory 
            Height          =   315
            Index           =   0
            Left            =   1680
            TabIndex        =   17
            Top             =   3045
            Width           =   4745
            _ExtentX        =   8361
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   310
            Left            =   2250
            TabIndex        =   16
            Top             =   2685
            Width           =   345
         End
         Begin VB.CommandButton cmdEdit_List 
            Caption         =   "แก้ไขรายการ"
            Height          =   345
            Index           =   0
            Left            =   10065
            TabIndex        =   24
            Top             =   3105
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Index           =   0
            Left            =   1680
            TabIndex        =   18
            Top             =   3405
            Width           =   840
            _ExtentX        =   1482
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtPrice_eva 
            Height          =   315
            Index           =   0
            Left            =   8265
            TabIndex        =   21
            Top             =   2685
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtTotPrice_eva 
            Height          =   315
            Index           =   0
            Left            =   8265
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   3045
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Index           =   0
            Left            =   8265
            TabIndex        =   22
            Top             =   3405
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtTotPrice 
            Height          =   315
            Index           =   0
            Left            =   8265
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   3765
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin GridEX20.GridEX grdData 
            Height          =   2295
            Left            =   135
            TabIndex        =   14
            Top             =   240
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   4048
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            TabKeyBehavior  =   1
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            BorderStyle     =   2
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSB01.frx":0728
            FormatStyle(2)  =   "frmEMSSB01.frx":0884
            FormatStyle(3)  =   "frmEMSSB01.frx":0934
            FormatStyle(4)  =   "frmEMSSB01.frx":09E8
            FormatStyle(5)  =   "frmEMSSB01.frx":0AC0
            FormatStyle(6)  =   "frmEMSSB01.frx":0B78
            FormatStyle(7)  =   "frmEMSSB01.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB01.frx":0C78
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   71
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtMake_name 
            Height          =   315
            Left            =   2625
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   2685
            Width           =   3795
            _ExtentX        =   6694
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtMake_code 
            Height          =   315
            Left            =   1680
            TabIndex        =   15
            Top             =   2685
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   9999999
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
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาจริง รวม"
            Height          =   195
            Left            =   6840
            TabIndex        =   82
            Top             =   3770
            Width           =   1365
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาประมาณ รวม"
            Height          =   225
            Left            =   6840
            TabIndex        =   81
            Top             =   3050
            Width           =   1365
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2610
            TabIndex        =   80
            Top             =   3410
            Width           =   645
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รายการสิ่งของ"
            Height          =   195
            Left            =   240
            TabIndex        =   79
            Top             =   3050
            Width           =   1365
         End
         Begin VB.Label lblMake_code 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   390
            TabIndex        =   75
            Top             =   2690
            Width           =   1200
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1095
            TabIndex        =   56
            Top             =   3410
            Width           =   510
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาประมาณ หน่วยละ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6630
            TabIndex        =   55
            Top             =   2690
            Width           =   1575
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาจริง หน่วยละ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6750
            TabIndex        =   54
            Top             =   3410
            Width           =   1455
         End
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5775
         TabIndex        =   70
         Top             =   6285
         Width           =   675
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8820
         TabIndex        =   69
         Top             =   6290
         Width           =   945
      End
      Begin VB.Label Label27 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2970
         TabIndex        =   68
         Top             =   6290
         Width           =   675
      End
      Begin VB.Label Label28 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   60
         TabIndex        =   67
         Top             =   6290
         Width           =   465
      End
   End
End
Attribute VB_Name = "frmEMSSB01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB01"
Private Const FORM_TITLE = "จัดทำใบเบิกของ (พ. 20)"
Private Const SCREEN_ID = "EMSSB01"
Private mSCREEN_NO As String

Public mLogin As Boolean
Private mLock As clsLockUI

Dim mCArray_E As CgrdArray 'ครุภัณฑ์เครื่องจักรกล
Dim mCGridEx_E As CGridEX

Dim mCArray_P As CgrdArray 'ครุภันฑ์สำนักงาน
Dim mCGridEx_P As CGridEX

Dim mCArray_unit As CgrdArray 'หมายเลข F20

Dim mIn_Out As String

Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode

Private Type TypeInput_Stack
   F020_id As String
   F104_id As String
   Tot_lst As String
   tot_price As String
   To_org_id As String
   
End Type
Private mStack As TypeInput_Stack

Private mServiceName As String
Private mEF020_no As String
Private mTot_quotation_price As String
Private mTot_price As String
Private mPartType As String

Private Enum F20INFO
   org_id
   f20_id
   f20_no
   f20_date
   part_type
   part_type_desc
   BUY_DESCRIPTION
   from_desc
   inform
   consign_addr
   procure_reason
   tot_list
   TOT_PRICE_M
   doc_status
   FLAG_REC
   STATUS_M
   STATUS_DESC
   APPR_DATE
   APPR_NAME
   APPR_POS
   create_user
   create_datetime
   update_user
   update_datetime
End Enum

Private Enum F20DCOL
   D_F20_ORDER_NO
   D_QUANTITY
   D_UNIT_ID
   D_UNIT_CODE
   D_UNIT_NAME
   D_ORDER_DETAIL
   D_EQ_TYPE_CODE
   D_EQ_TYPE_NAME
   D_QUOTATION_PRICE
   D_TOT_QUOTATION_PRICE
   D_REAL_PRICE
   D_TOT_REAL_PRICE
   D_TYPE_GRD_DETAIL
   D_COL_COUNT
End Enum

Private Enum F20ECOL
   E_F20_ORDER_NO
   e_quantity
   e_unit_id
   e_unit_code
   e_unit_name
   e_order_detail
   E_ASSET_OFF_EQ_ID
   E_ASSET_OFF_EQ_CODE
   E_ASSET_OFF_EQ_NAME
   E_OFF_EQ_TYPE_CODE
   E_OFF_EQ_TYPE_NAME
   e_quotation_price
   e_tot_quotation_price
   E_REAL_PRICE
   E_TOT_REAL_PRICE
   E_TYPE_GRD_DETAIL
   E_COL_COUNT
End Enum

Private Enum unitcol
   CONST_NO
   CONST_UNIT_ID
   CONST_UNIT_CODE
   CONST_UNIT_LNAME
   CONST_UNIT_SNAME
   CONST_REMARK
   CONST_CREATE_USER
   CONST_CREATE_DATE
   CONST_UPDATE_USER
   CONST_UPDATE_DATE
   CONST_COL_COUNT
End Enum

Private Type tF20Info
   sOrgID As String
   sF20Id As String
   sF20No As String
   sF20Date As String
   sPartType As String
   sPartTypeDesc As String
   sFromDesc As String
   sInForm As String
   sConSignAddr As String
   sProCreReason As String
   sTotList As String
   sTotPrice As String
   sDocStatus As String
   sFlagRec As String
   sSTATUS As String
   sStatusDesc As String
   sApprDate As String
   sApprName As String
   sApprPos As String
End Type

Private Check_org As Boolean
Private Check_org_status As Boolean
Private sCode As String
Private blnLoadLstF104_D As Boolean

Private mOld_Doc_no As String
Private mDOC_STATUS As String
Private mSTATUS As String

Private mF20_No As String
Private mTmpF20_No As String

Private mF20Data As tF20Info

Private m_is_txtF20NoChange As Boolean
Private mTotprice As Double

Public Property Let P_PART_TYPE(pData As String)
   mPartType = pData
End Property

Public Property Let pIn_Out(pData As String)
   mIn_Out = pData
End Property

Private Sub cboTypeUtensils_Change()
   On Error GoTo ErrHandle
      If cboTypeUtensils.listindex = 0 Then
         Frame4.Visible = True
         Frame2.Visible = False
      ElseIf cboTypeUtensils.listindex = 1 Then
         Frame4.Visible = False
         Frame2.Visible = True
      End If
      Call Clear
      Call Clear_Detail
      Call SetSubMode(Initial)
      Call SetButton_UI(mScreenMasterMode.Mode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboTypeUtensils_Change")
   Err.Raise gErrhandler.LastErrNo, "cboTypeUtensils_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboTypeUtensils_Click()
   On Error GoTo ErrHandle
      
      Call cboTypeUtensils_Change
   
BEFORE_EXIT:
      Exit Sub
ErrHandle:
      Call gErrhandler.LogError(MODULE_NAME, "cboTypeUtensils_Click")
      Err.Raise gErrhandler.LastErrNo, "cboTypeUtensils_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
      Call Clear
      Call Clear_Detail
      mScreenMasterMode.Mode = Add
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call SetSubMode(Ready)
      txtF020_no.SetFocus
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdAdd_List_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      Call Clear_Detail
      mScreenDetailMode.Mode = Add
      Call SetSubMode(mScreenDetailMode.Mode)
      
      If Not mLock Is Nothing Then mLock.UnlockUI
      If gCurrAppPartType = gAppType.App_Part_Type_E Then
          txtMake_code.SetFocus
      ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
         txtAssetOffEqCode.SetFocus
      End If
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
      If mScreenMasterMode.Mode = Add Then
         Call Clear
         Call Clear_Detail
         mScreenMasterMode.Mode = Initial
      ElseIf mScreenMasterMode.Mode = edit Then
         mF20_No = mTmpF20_No
         If Not E11_GetF20 Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            If txtF020_no.Enabled And txtF020_no.Visible Then
               txtF020_no.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         mScreenMasterMode.Mode = Ready
         Call FillData
      End If
      
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call SetSubMode(mScreenMasterMode.Mode)
      
      If gCurrAppPartType = gAppType.App_Part_Type_E Then
         If grdData.ItemCount > 0 Then
            Call FillDetail
         End If
      ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
         If grdData2.ItemCount > 0 Then
            Call FillDetail
         End If
      End If
      
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtF020_no.Enabled And txtF020_no.Visible Then
      txtF020_no.SetFocus
    End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdCancel_List_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Integer
      mScreenDetailMode.Mode = Initial
      Call SetSubMode(mScreenDetailMode.Mode)
      
      If Index = 0 Then
         row = grdData.row
         If mCArray_E.ItemCount <= 0 Then
'            Call Clear
            Call Clear_Detail
            GoTo BEFORE_EXIT
         End If
         mCGridEx_E.Rebind
         grdData.row = row
         Call FillDetail
      ElseIf Index = 1 Then
         row = grdData2.row
          If mCArray_P.ItemCount <= 0 Then
'            Call Clear
            Call Clear_Detail
            GoTo BEFORE_EXIT:
         End If
         mCGridEx_P.Rebind
         grdData2.row = row
         Call FillDetail
      End If
      
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
   mskDate(Index).SetFocus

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not E11_DelF20 Then GoTo BEFORE_EXIT
   
   Call Clear
   Call Clear_Detail
   mScreenMasterMode.Mode = Initial
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetSubMode(mScreenMasterMode.Mode)
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mTmpF20_No = txtF020_no.Text
   
   mScreenMasterMode.Mode = edit
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call SetSubMode(Ready)
   txtF020_no.SetFocus
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub


Private Sub cmdEdit_List_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'      mScreenDetailMode.Mode = edit
'      Call SetSubMode(mScreenDetailMode.Mode)
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   Dim row As Long
   
   Dim pData() As String
   If Index = 0 Then
      row = grdData.row
      ReDim pData(D_COL_COUNT) As String
      
      mCArray_E(row, D_UNIT_CODE) = txtUnitCode(Index).Text
      If Trim$(txtInventory(Index).Text) <> "" Then
         mCArray_E(row, D_TYPE_GRD_DETAIL) = 1
         mCArray_E(row, D_EQ_TYPE_NAME) = txtMake_name.Text
         mCArray_E(row, D_ORDER_DETAIL) = txtInventory(Index).Text
      Else
         mCArray_E(row, D_TYPE_GRD_DETAIL) = 0
         mCArray_E(row, D_ORDER_DETAIL) = txtMake_name.Text
      End If
      mCArray_E(row, D_F20_ORDER_NO) = FormatNumber(row, 0)
      mCArray_E(row, D_QUANTITY) = FormatNumber(txtQuantity(Index).Text, 0)
      mCArray_E(row, D_UNIT_ID) = txtUnitName(Index).tag
      mCArray_E(row, D_UNIT_NAME) = txtUnitName(Index).Text

      mCArray_E(row, D_EQ_TYPE_CODE) = txtMake_code.Text
      
      If val(FormatNumber(txtPrice_eva(Index).Text, 2)) = 0 Then
         mCArray_E(row, D_QUOTATION_PRICE) = "-"
      Else
         mCArray_E(row, D_QUOTATION_PRICE) = FormatNumber(txtPrice_eva(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice_eva(Index).Text, 2)) = 0 Then
         mCArray_E(row, D_TOT_QUOTATION_PRICE) = "-"
      Else
         mCArray_E(row, D_TOT_QUOTATION_PRICE) = FormatNumber(txtTotPrice_eva(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtPrice(Index).Text, 2)) = 0 Then
         mCArray_E(row, D_REAL_PRICE) = "-"
      Else
         mCArray_E(row, D_REAL_PRICE) = FormatNumber(txtPrice(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice(Index).Text, 2)) = 0 Then
         mCArray_E(row, D_TOT_REAL_PRICE) = "-"
      Else
         mCArray_E(row, D_TOT_REAL_PRICE) = FormatNumber(txtTotPrice(Index).Text, 2)
      End If
      
      
   mCGridEx_E.RefreshRowIndex (grdData.row)
   mCGridEx_E.Rebind
   grdData.row = row

   Else
      row = grdData2.row
      ReDim pData(E_COL_COUNT) As String
      
         mCArray_P(row, E_ASSET_OFF_EQ_CODE) = txtAssetOffEqCode.Text
      If Trim$(txtInventory(Index).Text) <> "" Then
         mCArray_P(row, E_TYPE_GRD_DETAIL) = 1
         mCArray_P(row, E_ASSET_OFF_EQ_NAME) = txtAssetOffEqName.Text
         mCArray_P(row, e_order_detail) = txtInventory(Index).Text
      Else
         mCArray_P(row, E_TYPE_GRD_DETAIL) = 0
         mCArray_P(row, e_order_detail) = txtAssetOffEqName.Text
      End If
      
      mCArray_P(row, E_F20_ORDER_NO) = FormatNumber(row, 0)
      mCArray_P(row, e_quantity) = FormatNumber(txtQuantity(Index).Text, 0)
      mCArray_P(row, e_unit_id) = txtUnitName(Index).tag
      mCArray_P(row, e_unit_code) = txtUnitCode(Index).Text
      mCArray_P(row, e_unit_name) = txtUnitName(Index).Text
'      mCArray_P(row, E_ORDER_DETAIL) = txtInventory(Index).Text
      mCArray_P(row, E_ASSET_OFF_EQ_ID) = txtAssetOffEqName.tag
      
      If val(FormatNumber(txtPrice_eva(Index).Text, 2)) = 0 Then
         mCArray_P(row, e_quotation_price) = "-"
      Else
         mCArray_P(row, e_quotation_price) = FormatNumber(txtPrice_eva(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice_eva(Index).Text, 2)) = 0 Then
         mCArray_P(row, e_tot_quotation_price) = "-"
      Else
         mCArray_P(row, e_tot_quotation_price) = FormatNumber(txtTotPrice_eva(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtPrice(Index).Text, 2)) = 0 Then
         mCArray_P(row, E_REAL_PRICE) = "-"
      Else
         mCArray_P(row, E_REAL_PRICE) = FormatNumber(txtPrice(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice(Index).Text, 2)) = 0 Then
         mCArray_P(row, E_TOT_REAL_PRICE) = "-"
      Else
         mCArray_P(row, E_TOT_REAL_PRICE) = FormatNumber(txtTotPrice(Index).Text, 2)
      End If
      
      mCGridEx_P.RefreshRowIndex (grdData2.row)
      mCGridEx_P.Rebind
      grdData2.row = row
      
   End If

      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call Me.Hide
   RaiseEvent UnloadForm
   Call Unload(Me)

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

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSSB24
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSSB24
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtMake_code.Text = frm.gId
         txtMake_name.Text = frm.gDesc
'         Call EnabledRentGroup(True)
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Eng_Click")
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
   
   Dim retCode As Long
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB01
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB01
   
   Call Load(frmPrev)
   
   clsRpt.SET_F20_ID = mF20Data.sF20Id
   clsRpt.SET_VSP = frmPrev.mSVSP
   
   If Not clsRpt.Previews(retCode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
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
   
   If mScreenMasterMode.Mode <> Add And mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mScreenMasterMode.Mode
      Case Add
         If Not E11_InsF20 Then
            GoTo BEFORE_EXIT
         End If
         
      Case edit
         If Not E11_UpdF20 Then
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   If Not E11_GetF20 Then
      GoTo BEFORE_EXIT
   End If
   
   Call FillData
   Call FillDetail
   
   mScreenMasterMode.Mode = Ready
   mScreenDetailMode.Mode = Initial
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call SetSubMode(mScreenDetailMode.Mode)
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdSave_List_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   Dim pData() As String
   If Index = 0 Then
      ReDim pData(D_COL_COUNT) As String
      
      
      If txtInventory(Index).Text <> "" Then
         pData(D_TYPE_GRD_DETAIL) = 1
         pData(D_EQ_TYPE_NAME) = txtMake_name.Text
         pData(D_ORDER_DETAIL) = txtInventory(Index).Text
      Else
         pData(D_TYPE_GRD_DETAIL) = 0
         pData(D_ORDER_DETAIL) = txtMake_name.Text
      End If
      pData(D_F20_ORDER_NO) = FormatNumber(mCArray_E.ItemCount + 1, 0)
      pData(D_QUANTITY) = FormatNumber(txtQuantity(Index).Text, 0)
      pData(D_UNIT_ID) = txtUnitName(Index).tag
      pData(D_UNIT_CODE) = txtUnitCode(Index).Text
      pData(D_UNIT_NAME) = txtUnitName(Index).Text
      pData(D_EQ_TYPE_CODE) = txtMake_code.Text
      
      If val(FormatNumber(txtPrice_eva(Index).Text, 2)) = 0 Then
         pData(D_QUOTATION_PRICE) = "-"
      Else
            pData(D_QUOTATION_PRICE) = FormatNumber(txtPrice_eva(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice_eva(Index).Text, 2)) = 0 Then
         pData(D_TOT_QUOTATION_PRICE) = "-"
      Else
         pData(D_TOT_QUOTATION_PRICE) = FormatNumber(txtTotPrice_eva(Index).Text, 2)
      End If

      If val(FormatNumber(txtPrice(Index).Text, 2)) = 0 Then
         pData(D_REAL_PRICE) = "-"
      Else
         pData(D_REAL_PRICE) = FormatNumber(txtPrice(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice(Index).Text, 2)) = 0 Then
         pData(D_TOT_REAL_PRICE) = "-"
      Else
         pData(D_TOT_REAL_PRICE) = FormatNumber(txtTotPrice(Index).Text, 2)
      End If
      
            
   mCArray_E.Add (pData)
   mCGridEx_E.Rebind
   grdData.row = mCArray_E.ItemCount

   Else
      ReDim pData(E_COL_COUNT) As String
      
      If txtInventory(Index).Text <> "" Then
         pData(E_TYPE_GRD_DETAIL) = 1
         pData(E_ASSET_OFF_EQ_NAME) = txtAssetOffEqName.Text
         pData(e_order_detail) = txtInventory(Index).Text
      Else
         pData(E_TYPE_GRD_DETAIL) = 0
         pData(e_order_detail) = txtAssetOffEqName.Text
      End If
      
      pData(E_F20_ORDER_NO) = FormatNumber(mCArray_P.ItemCount + 1, 0)
      pData(e_quantity) = FormatNumber(txtQuantity(Index).Text, 0)
      pData(e_unit_id) = txtUnitName(Index).tag
      pData(e_unit_code) = txtUnitCode(Index).Text
      pData(e_unit_name) = txtUnitName(Index).Text
      pData(E_ASSET_OFF_EQ_ID) = txtAssetOffEqName.tag
      pData(E_ASSET_OFF_EQ_CODE) = txtAssetOffEqCode.Text
      pData(E_OFF_EQ_TYPE_CODE) = txtOffEqTypeCode.Text
      pData(E_OFF_EQ_TYPE_NAME) = txtOffEqTypeName.Text
      
      If val(FormatNumber(txtPrice_eva(Index).Text, 2)) = 0 Then
         pData(e_quotation_price) = "-"
      Else
         pData(e_quotation_price) = FormatNumber(txtPrice_eva(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice_eva(Index).Text, 2)) = 0 Then
         pData(e_tot_quotation_price) = "-"
      Else
         pData(e_tot_quotation_price) = FormatNumber(txtTotPrice_eva(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtPrice(Index).Text, 2)) = 0 Then
         pData(E_REAL_PRICE) = "-"
      Else
         pData(E_REAL_PRICE) = FormatNumber(txtPrice(Index).Text, 2)
      End If
      
      If val(FormatNumber(txtTotPrice(Index).Text, 2)) = 0 Then
         pData(E_TOT_REAL_PRICE) = "-"
      Else
         pData(E_TOT_REAL_PRICE) = FormatNumber(txtTotPrice(Index).Text, 2)
      End If
      
      mCArray_P.Add (pData)
      mCGridEx_P.Rebind
      grdData2.row = mCArray_P.ItemCount
      
   End If
   mScreenDetailMode.Mode = Add
   Call SetSubMode(mScreenDetailMode.Mode)
   Call Clear_Detail
      
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnCmdF20NoClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   txtF020_no.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub OnCmdF20NoClick()
On Error GoTo ErrHandle
Dim frm As frmEMSSB02
Dim sF20Id As String
Dim sF20No As String
Dim sF20Date As String
Dim sBuyDesCription As String

   Set frm = New frmEMSSB02
   Load frm
   If cboTypeUtensils.listindex = 0 Then
      frm.part_type = "E"
   Else
      frm.part_type = "P"
   End If
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   sF20Id = frm.gF20_Id
   sF20No = frm.gF20_NO
   sF20Date = frm.gF20_DATE
   sBuyDesCription = frm.gBUY_DESCRIPTION
   
   mF20_No = sF20No
   
   If Not E11_GetF20 Then GoTo BEFORE_EXIT:
   
   Call FillData
   
   If cboTypeUtensils.listindex = 0 Then
      If grdData.Rowcount > 0 Then
         mScreenMasterMode.Mode = Ready
      Else
         mScreenMasterMode.Mode = Initial
      End If
   Else
      If grdData2.Rowcount > 0 Then
         mScreenMasterMode.Mode = Ready
      Else
         mScreenMasterMode.Mode = Initial
      End If
   End If
   
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call FillDetail
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdF20NoClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub


Private Sub cmdUnit_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmUnit
Set frm = New frmUnit

   frm.Show vbModal
   
   
   If frm.Choose Then
      txtUnitCode(Index).Text = frm.UnitCode
      txtUnitName(Index).tag = frm.UnitID
      txtUnitName(Index).Text = frm.UnitName
   End If
   
   
   Call Unload(frm)
   Set frm = Nothing
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUnit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdF20NoClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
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
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE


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
Dim obj As control

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   mScreenMasterMode.Mode = Initial
   
   Call SetServiceCode
    
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call InitGrid2
   m_is_txtF20NoChange = False
   Set mCArray_unit = New CgrdArray
   
   cboTypeUtensils.AddItem "ครุภัณฑ์เครื่องจักรกล"
   cboTypeUtensils.AddItem "ครุภัณฑ์สำนักงาน"
   lblstatus.Caption = ""
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      cboTypeUtensils.listindex = 0
   Else
      cboTypeUtensils.listindex = 1
   End If
   
   Call cboTypeUtensils_Change
   
   Call SetMode(Me, Initial)
   Call SetSubMode(Initial)
   Call SetButton_UI(Initial)
   Call loadGOfficer
   
   cmdView(0).Enabled = cBoolTag(cmdSearch.tag)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "From_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetServiceCode()
On Error GoTo ErrHandle

   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdPrint.tag = SERVICE_CODE_PRINT
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_GXColumns() As GXColumn
Dim m_ColCount As Long
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 3, jgexAlignRight)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "D_UNIT_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "D_UNIT_CODE", 0, jgexAlignCenter, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 5, jgexAlignLeft)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "D_EQ_TYPE_CODE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "D_EQ_TYPE_NAME", 0, jgexAlignCenter, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประมาณ", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประมาณ(รวม)", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจริง", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจริง(รวม)", 3, jgexAlignRight)
m_TotalWidth = 20


Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

Set mCGridEx_E = New CGridEX
Set mCArray_E = New CgrdArray
Call mCArray_E.init(F20DCOL.D_COL_COUNT)
Call mCGridEx_E.InitObject(grdData, mCArray_E, , False)

mCGridEx_E.AutoSortColumn = False
mCGridEx_E.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle
Dim m_GXColumns() As GXColumn
Dim m_ColCount As Long
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData2, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 3, jgexAlignRight)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E_UNIT_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E_UNIT_CODE", 0, jgexAlignCenter, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 5, jgexAlignLeft)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E_ASSET_OFF_EQ_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E_ASSET_OFF_EQ_CODE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E_ASSET_OFF_EQ_NAME", 0, jgexAlignCenter, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E_OFF_EQ_TYPE_CODE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E_OFF_EQ_TYPE_NAME", 0, jgexAlignCenter, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประมาณ", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประมาณ(รวม)", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจริง", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจริง(รวม)", 3, jgexAlignRight)
m_TotalWidth = 20

Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)

Set mCGridEx_P = New CGridEX
Set mCArray_P = New CgrdArray
Call mCArray_P.init(F20ECOL.E_COL_COUNT)
Call mCGridEx_P.InitObject(grdData2, mCArray_P, , False)

mCGridEx_P.AutoSortColumn = False
mCGridEx_P.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   If Not mLock Is Nothing Then Set mLock = Nothing
   Set mCGridEx_E = Nothing
   Set mCArray_E = Nothing
   Set mCGridEx_P = Nothing
   Set mCArray_P = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SetButton_UI(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        
         Case Initial
            For Each obj In Me
               
               If (TypeOf obj Is SmartTextBox) Or (TypeOf obj Is ComboBox) Then
                  obj.Locked = True
               End If
               
               If (TypeOf obj Is OptionButton) Then
                  obj.BackColor = COLOR_TAB_PANEL
               End If
               If TypeOf obj Is ComboBox Then
                  obj.Enabled = False
                  If obj.name = cboTypeUtensils.name Then
                     obj.Enabled = False
                     obj.Locked = True
                  End If
               End If
               If TypeOf obj Is ComboSelect Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is MaskEdBox Then
                  obj.Enabled = False
               End If
               If (TypeOf obj Is SmartTextBox) Then
                  If obj.name = txtF020_no.name Then
                  obj.Locked = False
                  obj.Enabled = True
                  End If
               End If
               If (TypeOf obj Is CommandButton) Then
                  If obj.name = cmdDate(0).name _
                     Or obj.name = cmdDate(1).name _
                     Or obj.name = cmdMake.name _
                     Or obj.name = cmdUnit(0).name _
                     Or obj.name = cmdUnit(1).name _
                     Or obj.name = cmdAssetOffEq.name Then
                     
                     obj.Enabled = False
                  ElseIf obj.name = cmdView(0).name Then
                     obj.Enabled = True
                  End If
               End If
            Next
            
            
         Case Add
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Then
                  If obj.name = txtAssetOffEqCode.name _
                     Or obj.name = txtMake_code.name _
                     Or obj.name = txtQuantity(0).name _
                     Or obj.name = txtQuantity(1).name _
                     Or obj.name = txtInventory(0).name _
                     Or obj.name = txtInventory(1).name _
                     Or obj.name = txtPrice_eva(0).name _
                     Or obj.name = txtPrice_eva(1).name _
                     Or obj.name = txtPrice(0).name _
                     Or obj.name = txtPrice(1).name Then
                      obj.Locked = True
                  Else
                     obj.Locked = False
                  End If
               End If
               
               If TypeOf obj Is ComboSelect Then
                  obj.Enabled = True
               End If
               
                If TypeOf obj Is ComboBox Then
                  obj.Enabled = False
               End If
               
               If TypeOf obj Is MaskEdBox Then
                  obj.Enabled = True
               End If
               
               If (TypeOf obj Is CommandButton) Then
                  If obj.name = cmdDate(0).name _
                     Or obj.name = cmdDate(1).name Then
                     
                     obj.Enabled = True
                  ElseIf obj.name = cmdMake.name _
                     Or obj.name = cmdUnit(0).name _
                     Or obj.name = cmdUnit(1).name _
                     Or obj.name = cmdAssetOffEq.name Then
                     
                     obj.Enabled = False
                  ElseIf obj.name = cmdView(0).name Then
                         obj.Enabled = False
                  End If
                  
                  
               End If
            Next
            
        
         Case edit
                  For Each obj In Me
            
                     If (TypeOf obj Is SmartTextBox) Then
                        If obj.name = txtAssetOffEqCode.name _
                           Or obj.name = txtMake_code.name _
                           Or obj.name = txtQuantity(0).name _
                           Or obj.name = txtQuantity(1).name _
                           Or obj.name = txtInventory(0).name _
                           Or obj.name = txtInventory(1).name _
                           Or obj.name = txtPrice_eva(0).name _
                           Or obj.name = txtPrice_eva(1).name _
                           Or obj.name = txtPrice(0).name _
                           Or obj.name = txtPrice(1).name Then
                            obj.Locked = True
                        Else
                           obj.Locked = False
                        End If
                     End If
                     If TypeOf obj Is ComboBox Then
                        obj.Enabled = False
                     End If
                     If TypeOf obj Is ComboSelect Then
                        obj.Enabled = True
                     End If
                      If TypeOf obj Is MaskEdBox Then
                        obj.Enabled = True
                     End If
                     If (TypeOf obj Is CommandButton) Then
                        If obj.name = cmdDate(0).name _
                           Or obj.name = cmdDate(1).name _
                           Or obj.name = cmdMake.name _
                           Or obj.name = cmdUnit(0).name _
                           Or obj.name = cmdUnit(1).name _
                           Or obj.name = cmdAssetOffEq.name Then
                           
                           obj.Enabled = True
                        ElseIf obj.name = cmdView(0).name Then
                           obj.Enabled = False
                        End If
                     End If
                  Next
         Case Ready
            
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  If obj.name = txtF020_no.name Then
                     obj.Locked = False
                     obj.Enabled = True
                  Else
                     obj.Locked = True
                  End If
                     
                     
               End If
               If TypeOf obj Is ComboBox Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is ComboSelect Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is MaskEdBox Then
                  obj.Enabled = False
               End If
               If (TypeOf obj Is CommandButton) Then
                  If obj.name = cmdDate(0).name _
                     Or obj.name = cmdDate(1).name _
                     Or obj.name = cmdMake.name _
                     Or obj.name = cmdUnit(0).name _
                     Or obj.name = cmdUnit(1).name _
                     Or obj.name = cmdAssetOffEq.name Then
                     
                     obj.Enabled = False
                  ElseIf obj.name = cmdView(0).name Then
                     obj.Enabled = True
                     
                  End If
               End If
            Next obj
    End Select
    
    If mF20Data.sDocStatus = "Y" Then
       cmdDelete.Enabled = False
       cmdEdit.Enabled = False
    ElseIf mF20Data.sDocStatus = "N" Then
       cmdDelete.Enabled = cBoolTag(cmdDelete.tag) And p_iActMode = Ready
       cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And p_iActMode = Ready
    End If
    
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_UI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetSubMode(ByVal pSubMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim sRenterType As String
   
   Dim Index As Integer
   mScreenDetailMode.Mode = pSubMode
   Index = cboTypeUtensils.listindex
   
   cmdSave_List(Index).Visible = False
   cmdCancel_List(Index).Visible = False
   
   Select Case pSubMode
   Case Enum_ScrMode.Add, Enum_ScrMode.edit
      cmdAdd_List(Index).Visible = False
      cmdEdit_List(Index).Visible = False
      cmdDelete_List(Index).Visible = False
      cmdSave_List(Index).Visible = True
      cmdCancel_List(Index).Visible = True
      If Index = 0 Then
         grdData.Enabled = False
         cmdMake.Enabled = True
      Else
         grdData2.Enabled = False
         cmdAssetOffEq.Enabled = True
      End If
      
      cmdUnit(Index).Enabled = True
      txtAssetOffEqCode.Locked = False
      txtMake_code.Locked = False
      txtQuantity(Index).Locked = False
      txtInventory(Index).Locked = False
      txtPrice_eva(Index).Locked = False
      txtPrice(Index).Locked = False
      txtUnitCode(Index).Locked = False
   Case Else
            
      Select Case mScreenMasterMode.Mode
         Case Enum_ScrMode.Add
            cmdAdd_List(Index).Visible = True
            cmdEdit_List(Index).Visible = True
            cmdDelete_List(Index).Visible = True
            cmdAdd_List(Index).Enabled = True
            cmdEdit_List(Index).Enabled = True
            cmdDelete_List(Index).Enabled = True
            cmdSave_List(Index).Visible = False
            cmdCancel_List(Index).Visible = False
            If Index = 0 Then
               grdData.Enabled = True
               cmdMake.Enabled = True
            Else
               grdData2.Enabled = True
               cmdAssetOffEq.Enabled = True
            End If
'            txtAssetOffEqCode.Locked = True
'            txtMake_code.Locked = True
'            txtQuantity(Index).Locked = True
'            txtInventory(Index).Locked = True
'            txtPrice_eva(Index).Locked = True
'            txtPrice(Index).Locked = True
'            txtUnitCode(Index).Locked = True
            cmdUnit(Index).Enabled = True
            txtAssetOffEqCode.Locked = False
            txtMake_code.Locked = False
            txtQuantity(Index).Locked = False
            txtInventory(Index).Locked = False
            txtPrice_eva(Index).Locked = False
            txtPrice(Index).Locked = False
            txtUnitCode(Index).Locked = False
            
         Case Enum_ScrMode.edit
            cmdAdd_List(Index).Visible = True
            cmdEdit_List(Index).Visible = True
            cmdDelete_List(Index).Visible = True
            cmdAdd_List(Index).Enabled = True
            cmdEdit_List(Index).Enabled = True
            cmdDelete_List(Index).Enabled = True
            cmdSave_List(Index).Visible = False
            cmdCancel_List(Index).Visible = False
            If Index = 0 Then
               grdData.Enabled = True
               cmdMake.Enabled = True
            Else
               grdData2.Enabled = True
               cmdAssetOffEq.Enabled = True
            End If
            
            cmdUnit(Index).Enabled = True
            txtAssetOffEqCode.Locked = False
            txtMake_code.Locked = False
            txtQuantity(Index).Locked = False
            txtInventory(Index).Locked = False
            txtPrice_eva(Index).Locked = False
            txtPrice(Index).Locked = False
            txtUnitCode(Index).Locked = False
         Case Else
            cmdAdd_List(Index).Visible = True
            cmdEdit_List(Index).Visible = True
            cmdDelete_List(Index).Visible = True
            cmdAdd_List(Index).Enabled = False
            cmdEdit_List(Index).Enabled = False
            cmdDelete_List(Index).Enabled = False
            cmdSave_List(Index).value = False
            cmdCancel_List(Index).value = False
            If Index = 0 Then
               grdData.Enabled = True
            Else
               grdData2.Enabled = True
            End If
            txtAssetOffEqCode.Locked = True
            txtMake_code.Locked = True
            txtQuantity(Index).Locked = True
            txtInventory(Index).Locked = True
            txtPrice_eva(Index).Locked = True
            txtPrice(Index).Locked = True
            txtUnitCode(Index).Locked = True
      End Select
      
      If Index = 0 Then
         If grdData.row <= 0 Then
            cmdEdit_List(Index).Enabled = False
            cmdDelete_List(Index).Enabled = False
            cmdMake.Enabled = False
            cmdUnit(Index).Enabled = False
            txtAssetOffEqCode.Locked = True
            txtMake_code.Locked = True
            txtQuantity(Index).Locked = True
            txtInventory(Index).Locked = True
            txtPrice_eva(Index).Locked = True
            txtPrice(Index).Locked = True
            txtUnitCode(Index).Locked = True
         End If
      ElseIf Index = 1 Then
         If grdData2.row <= 0 Then
            cmdDelete_List(Index).Enabled = False
            cmdEdit_List(Index).Enabled = False
            cmdAssetOffEq.Enabled = False
            cmdUnit(Index).Enabled = False
            txtAssetOffEqCode.Locked = True
            txtMake_code.Locked = True
            txtQuantity(Index).Locked = True
            txtInventory(Index).Locked = True
            txtPrice_eva(Index).Locked = True
            txtPrice(Index).Locked = True
            txtUnitCode(Index).Locked = True
         End If
      End If
   End Select

 
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubMode")
   Err.Raise gErrhandler.LastErrNo, "SetSubMode", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_Detail()
On Error GoTo ErrHandle
      
     Dim Index As Integer
     Index = cboTypeUtensils.listindex
     
     txtAssetOffEqName.Text = ""
     txtAssetOffEqCode.Text = ""
     txtMake_code.Text = ""
     txtQuantity(Index).Text = ""
     txtInventory(Index).Text = ""
     txtPrice_eva(Index).Text = ""
     txtPrice(Index).Text = ""
     txtTotPrice(Index).Text = ""
     txtTotPrice_eva(Index).Text = ""
     txtMake_name.Text = ""
     txtUnitCode(Index).Text = ""
     txtUnitName(Index).Text = ""
  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Detail")
   Err.Raise gErrhandler.LastErrNo, "Clear_Detail", gErrhandler.LastErrMsg
End Sub
Private Sub Clear()
On Error GoTo ErrHandle
   If Not m_is_txtF20NoChange Then
      txtF020_no.Text = ""
   End If
   mskDate(0).Text = gConstMskDate
   txtFrom_org_name.Text = ""
   txtInFrom.Text = ""
   txtTambon.Text = ""
   txtConsignAddr.Text = ""
   cboApprName.Text = ""
   txtApprPos.Text = ""
   mskDate(1).Text = gConstMskDate
   txtDateCreate.Text = ""
   txtDateModify.Text = ""
   txtUserCreate.Text = ""
   txtUserModify.Text = ""
   lblstatus.Caption = ""
   If mCArray_E.ItemCount > 0 Then
      mCArray_E.Clear
      mCGridEx_E.Rebind
   End If
   If mCArray_P.ItemCount > 0 Then
      mCArray_P.Clear
      mCGridEx_P.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear")
   Err.Raise gErrhandler.LastErrNo, "Clear", gErrhandler.LastErrMsg
End Sub

Private Function E11_GetF20() As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pData() As String
Dim pPartType As String
Dim lngRowCount As Long, lngColCount As Long
Dim cls As clsPipeData
Dim tmpstr As String

Dim i As Integer
   E11_GetF20 = False

   pSASD_In = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD_In, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "F20_NO", mF20_No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E11_GetF20", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   With mF20Data
      .sOrgID = SASDGetValue(gSaSc, pSASD_Out, "Org_ID")
      .sF20Id = SASDGetValue(gSaSc, pSASD_Out, "F20_ID")
      .sF20No = SASDGetValue(gSaSc, pSASD_Out, "F20_NO")
      .sF20Date = SASDGetValue(gSaSc, pSASD_Out, "F20_DATE")
      .sPartType = SASDGetValue(gSaSc, pSASD_Out, "PART_TYPE")
      .sPartTypeDesc = SASDGetValue(gSaSc, pSASD_Out, "PART_TYPE_DESC")
      .sFromDesc = SASDGetValue(gSaSc, pSASD_Out, "FROM_DESC")
      .sInForm = SASDGetValue(gSaSc, pSASD_Out, "INFORM")
      .sConSignAddr = SASDGetValue(gSaSc, pSASD_Out, "CONSIGN_ADDR")
      .sProCreReason = SASDGetValue(gSaSc, pSASD_Out, "PROCURE_REASON")
      .sTotList = SASDGetValue(gSaSc, pSASD_Out, "TOT_LIST")
      .sTotPrice = SASDGetValue(gSaSc, pSASD_Out, "TOT_PRICE")
      .sDocStatus = SASDGetValue(gSaSc, pSASD_Out, "DOC_STATUS")
      .sFlagRec = SASDGetValue(gSaSc, pSASD_Out, "FLAG_REC")
      .sSTATUS = SASDGetValue(gSaSc, pSASD_Out, "STATUS")
      .sStatusDesc = SASDGetValue(gSaSc, pSASD_Out, "STATUS_DESC")
      .sApprDate = SASDGetValue(gSaSc, pSASD_Out, "APPR_DATE")
      .sApprName = SASDGetValue(gSaSc, pSASD_Out, "APPR_NAME")
      .sApprPos = SASDGetValue(gSaSc, pSASD_Out, "APPR_POS")
   End With

   txtUserCreate.Text = SASDGetValue(gSaSc, pSASD_Out, "CREATE_USER")
   txtUserModify.Text = SASDGetValue(gSaSc, pSASD_Out, "UPDATE_USER")
   txtDateCreate.Text = ThaiDate(SASDGetValue(gSaSc, pSASD_Out, "CREATE_DATETIME"))
   txtDateModify.Text = ThaiDate(SASDGetValue(gSaSc, pSASD_Out, "UPDATE_DATETIME"))
   
   pPartType = mF20Data.sPartType
   'Output Data
   If pPartType = PART_TYPE_E Then
      lngRowCount = SASDGetValue(gSaSc, pSASD_Out, "D_REC_COUNT")
      lngColCount = SASDGetValue(gSaSc, pSASD_Out, "D_COL_COUNT")
   ElseIf pPartType = PART_TYPE_P Then
      lngRowCount = SASDGetValue(gSaSc, pSASD_Out, "E_REC_COUNT")
      lngColCount = SASDGetValue(gSaSc, pSASD_Out, "E_COL_COUNT")
   End If

   ReDim pData(lngColCount - 1) As String

   Set cls = New clsPipeData

   If Not cls.init(gSaSc, ColumnPipe, lngRowCount, lngColCount, pSASD_Out) Then GoTo BEFORE_EXIT
   mCArray_E.Clear
   mCArray_P.Clear
   If pPartType = PART_TYPE_E Then
      
      Call cls.SetValue(D_F20_ORDER_NO, "D_F20_ORDER_NO")
      Call cls.SetValue(D_QUANTITY, "D_QUANTITY")
      Call cls.SetValue(D_UNIT_ID, "D_UNIT_ID")
      Call cls.SetValue(D_UNIT_CODE, "D_UNIT_CODE")
      Call cls.SetValue(D_UNIT_NAME, "D_UNIT_NAME")
      Call cls.SetValue(D_ORDER_DETAIL, "D_ORDER_DETAIL")
      Call cls.SetValue(D_EQ_TYPE_CODE, "D_EQ_TYPE_CODE")
      Call cls.SetValue(D_EQ_TYPE_NAME, "D_EQ_TYPE_NAME")
      Call cls.SetValue(D_QUOTATION_PRICE, "D_QUOTATION_PRICE")
      Call cls.SetValue(D_TOT_QUOTATION_PRICE, "D_TOT_QUOTATION_PRICE")
      Call cls.SetValue(D_REAL_PRICE, "D_REAL_PRICE")
      Call cls.SetValue(D_TOT_REAL_PRICE, "D_TOT_REAL_PRICE")
   
      For i = 0 To lngRowCount - 1
         ReDim pData(0 To lngColCount) As String
            
         tmpstr = cls.GetValue(D_ORDER_DETAIL)
         If (tmpstr <> "") Then
            pData(D_TYPE_GRD_DETAIL) = 1
         Else
            pData(D_TYPE_GRD_DETAIL) = 0
         End If
   
         pData(D_F20_ORDER_NO) = FormatNumber(cls.GetValue(D_F20_ORDER_NO), 0)
         pData(D_QUANTITY) = FormatNumber(cls.GetValue(D_QUANTITY), 0)
         pData(D_UNIT_ID) = cls.GetValue(D_UNIT_ID)
         pData(D_UNIT_CODE) = cls.GetValue(D_UNIT_CODE)
         pData(D_UNIT_NAME) = cls.GetValue(D_UNIT_NAME)
         
         If (pData(D_TYPE_GRD_DETAIL) = 1) Then
            pData(D_ORDER_DETAIL) = tmpstr
            pData(D_EQ_TYPE_NAME) = cls.GetValue(D_EQ_TYPE_NAME)
         Else
            pData(D_ORDER_DETAIL) = cls.GetValue(D_EQ_TYPE_NAME)
            pData(D_EQ_TYPE_NAME) = tmpstr
         End If
         pData(D_EQ_TYPE_CODE) = cls.GetValue(D_EQ_TYPE_CODE)
         
         tmpstr = cls.GetValue(D_QUOTATION_PRICE)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(D_QUOTATION_PRICE) = "-"
         Else
            pData(D_QUOTATION_PRICE) = FormatNumber(tmpstr, 2)
         End If
         
         tmpstr = cls.GetValue(D_TOT_QUOTATION_PRICE)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(D_TOT_QUOTATION_PRICE) = "-"
         Else
            pData(D_TOT_QUOTATION_PRICE) = FormatNumber(tmpstr, 2)
         End If
         
         tmpstr = cls.GetValue(D_REAL_PRICE)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(D_REAL_PRICE) = "-"
         Else
            pData(D_REAL_PRICE) = FormatNumber(tmpstr, 2)
         End If
         
         tmpstr = cls.GetValue(D_TOT_REAL_PRICE)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(D_TOT_REAL_PRICE) = "-"
         Else
            pData(D_TOT_REAL_PRICE) = FormatNumber(tmpstr, 2)
         End If
                  
         mCArray_E.Add pData
      Next i
      mCGridEx_E.Rebind
   ElseIf pPartType = PART_TYPE_P Then
   
      Call cls.SetValue(E_F20_ORDER_NO, "E_F20_ORDER_NO")
      Call cls.SetValue(e_quantity, "E_QUANTITY")
      Call cls.SetValue(e_unit_id, "E_UNIT_ID")
      Call cls.SetValue(e_unit_code, "E_UNIT_CODE")
      Call cls.SetValue(e_unit_name, "E_UNIT_NAME")
      Call cls.SetValue(e_order_detail, "E_ORDER_DETAIL")
      Call cls.SetValue(E_ASSET_OFF_EQ_ID, "E_ASSET_OFF_EQ_ID")
      Call cls.SetValue(E_ASSET_OFF_EQ_CODE, "E_ASSET_OFF_EQ_CODE")
      Call cls.SetValue(E_ASSET_OFF_EQ_NAME, "E_ASSET_OFF_EQ_NAME")
      Call cls.SetValue(E_OFF_EQ_TYPE_CODE, "E_OFF_EQ_TYPE_CODE")
      Call cls.SetValue(E_OFF_EQ_TYPE_NAME, "E_OFF_EQ_TYPE_NAME")
      Call cls.SetValue(e_quotation_price, "E_QUOTATION_PRICE")
      Call cls.SetValue(e_tot_quotation_price, "E_TOT_QUOTATION_PRICE")
      Call cls.SetValue(E_REAL_PRICE, "E_REAL_PRICE")
      Call cls.SetValue(E_TOT_REAL_PRICE, "E_TOT_REAL_PRICE")
   
   
      For i = 0 To lngRowCount - 1
         ReDim pData(0 To lngColCount) As String
         
         tmpstr = cls.GetValue(e_order_detail)
         If (tmpstr <> "") Then
            pData(E_TYPE_GRD_DETAIL) = 1
         Else
            pData(E_TYPE_GRD_DETAIL) = 0
         End If
         

         pData(E_F20_ORDER_NO) = FormatNumber(cls.GetValue(E_F20_ORDER_NO), 0)
         pData(e_quantity) = FormatNumber(cls.GetValue(e_quantity), 0)
         pData(e_unit_id) = cls.GetValue(e_unit_id)
         pData(e_unit_code) = cls.GetValue(e_unit_code)
         pData(e_unit_name) = cls.GetValue(e_unit_name)
         
         
         If (pData(E_TYPE_GRD_DETAIL) = 1) Then
            pData(e_order_detail) = tmpstr
            pData(E_ASSET_OFF_EQ_NAME) = cls.GetValue(E_ASSET_OFF_EQ_NAME)
         Else
            pData(e_order_detail) = cls.GetValue(E_ASSET_OFF_EQ_NAME)
            pData(E_ASSET_OFF_EQ_NAME) = tmpstr
         End If
         pData(E_ASSET_OFF_EQ_CODE) = cls.GetValue(E_ASSET_OFF_EQ_CODE)
         pData(E_ASSET_OFF_EQ_ID) = cls.GetValue(E_ASSET_OFF_EQ_ID)
         pData(E_OFF_EQ_TYPE_CODE) = cls.GetValue(E_OFF_EQ_TYPE_CODE)
         pData(E_OFF_EQ_TYPE_NAME) = cls.GetValue(E_OFF_EQ_TYPE_NAME)
         
         tmpstr = cls.GetValue(e_quotation_price)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(e_quotation_price) = "-"
         Else
            pData(e_quotation_price) = FormatNumber(tmpstr, 2)
         End If
         
         tmpstr = cls.GetValue(e_tot_quotation_price)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(e_tot_quotation_price) = "-"
         Else
            pData(e_tot_quotation_price) = FormatNumber(tmpstr, 2)
         End If
         
         tmpstr = cls.GetValue(E_REAL_PRICE)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(E_REAL_PRICE) = "-"
         Else
            pData(E_REAL_PRICE) = FormatNumber(tmpstr, 2)
         End If
         
         tmpstr = cls.GetValue(E_TOT_REAL_PRICE)
         If IsEmpty(tmpstr) Then tmpstr = "0"
         
         If CDbl(tmpstr) = 0 Then
            pData(E_TOT_REAL_PRICE) = "-"
         Else
            pData(E_TOT_REAL_PRICE) = FormatNumber(tmpstr, 2)
         End If
         
         
         mCArray_P.Add pData
      Next i
   
      mCGridEx_P.Rebind
   End If
   
   E11_GetF20 = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSaSc, pSASD_In, pSASD_Out)
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E11_GetF20")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E11_InsF20() As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pData() As String
Dim pPartType As String
Dim lngRowCount As Long, lngColCount As Long
Dim lngRecordCount As Long
Dim cls As clsPipeData
Dim pF20Data As tF20Info
Dim i As Integer

Dim pF20OrderNo As String
Dim pQuntity As String
Dim pUnitId As String
Dim pOrderDetail As String
Dim pEqTypeCode As String
Dim pQuotationPrice As String
Dim pRealPrice As String
Dim pAssetOffEqID As String

Dim pTotPriceIns As Double




   E11_InsF20 = False

   pSASD_In = gSaSc.SASDAlloc
   
    pF20OrderNo = ""
    pQuntity = ""
    pUnitId = ""
    pOrderDetail = ""
    pEqTypeCode = ""
    pQuotationPrice = ""
    pRealPrice = ""
    pAssetOffEqID = ""
   
      With pF20Data
      .sOrgID = gUser.org_id
      .sF20Id = Trim$(mF20_No)
      .sF20No = Trim$(txtF020_no.Text)
      .sF20Date = DateDMY2YMD(mskDate(0).Text)
      .sPartType = gCurrAppPartType
'      .sPartTypeDesc = SASDGetValue(gSaSc, pSASD_Out, "PART_TYPE_DESC")
      .sFromDesc = Trim$(txtFrom_org_name.Text)
      .sInForm = Trim$(txtInFrom.Text)
      .sConSignAddr = Trim$(txtConsignAddr.Text)
      .sProCreReason = Trim$(txtTambon.Text)
'      .sTotList = SASDGetValue(gSaSc, pSASD_Out, "TOT_LIST")
'      .sTotPrice = SASDGetValue(gSaSc, pSASD_Out, "TOT_PRICE")
'      .sDocStatus = SASDGetValue(gSaSc, pSASD_Out, "DOC_STATUS")
'      .sFlagRec = SASDGetValue(gSaSc, pSASD_Out, "FLAG_REC")
'      .sSTATUS = SASDGetValue(gSaSc, pSASD_Out, "STATUS")
'      .sStatusDesc = SASDGetValue(gSaSc, pSASD_Out, "STATUS_DESC")
      .sApprDate = DateDMY2YMD(mskDate(1).Text)
      .sApprName = Trim$(cboApprName.Text)
      .sApprPos = Trim$(txtApprPos.Text)
   
   
   
      If Not SASDClear(gSaSc, pSASD_In) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "ORG_ID", .sOrgID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "F20_NO", .sF20No) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "F20_DATE", .sF20Date) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "FROM_DESC", .sFromDesc) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "INFORM", .sInForm) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "CONSIGN_ADDR", .sConSignAddr) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "PROCURE_REASON", .sProCreReason) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "APPR_DATE", .sApprDate) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "APPR_NAME", .sApprName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "APPR_POS", .sApprPos) Then GoTo BEFORE_EXIT
   End With
   
   pTotPriceIns = 0

   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      lngRecordCount = 0
      For i = 1 To mCArray_E.ItemCount
      
         lngRecordCount = lngRecordCount + 1
         
         If (mCArray_E(i, D_TYPE_GRD_DETAIL) = 1) Then
            pOrderDetail = pOrderDetail & mCArray_E(i, D_ORDER_DETAIL) & "|"
         Else
            pOrderDetail = pOrderDetail & "|"
         End If
         
         
          pF20OrderNo = pF20OrderNo & UnFormat_Number(mCArray_E(i, D_F20_ORDER_NO), 0) & "|"
          pQuntity = pQuntity & UnFormat_Number(mCArray_E(i, D_QUANTITY), 0) & "|"
          pUnitId = pUnitId & mCArray_E(i, D_UNIT_ID) & "|"
          pEqTypeCode = pEqTypeCode & mCArray_E(i, D_EQ_TYPE_CODE) & "|"
          
         If mCArray_E(i, D_QUOTATION_PRICE) = "-" Then
            pQuotationPrice = pQuotationPrice & UnFormat_Number("0", 2) & "|"
         Else
            pQuotationPrice = pQuotationPrice & UnFormat_Number(mCArray_E(i, D_QUOTATION_PRICE), 2) & "|"
         End If
         
         If mCArray_E(i, D_REAL_PRICE) = "-" Then
            pRealPrice = pRealPrice & UnFormat_Number("0", 2) & "|"
         Else
            pRealPrice = pRealPrice & UnFormat_Number(mCArray_E(i, D_REAL_PRICE), 2) & "|"
         End If
         
         If mCArray_E(i, D_TOT_REAL_PRICE) = "-" Then
            pTotPriceIns = pTotPriceIns + 0
         Else
            pTotPriceIns = pTotPriceIns + val(UnFormat_Number(mCArray_E(i, D_TOT_REAL_PRICE), 2))
         End If
         
      Next i
      pF20OrderNo = Mid$(pF20OrderNo, 1, (Len(pF20OrderNo) - 1))
      pQuntity = Mid$(pQuntity, 1, Len(pQuntity) - 1)
      pUnitId = Mid$(pUnitId, 1, Len(pUnitId) - 1)
      pOrderDetail = Mid$(pOrderDetail, 1, Len(pOrderDetail) - 1)
      pEqTypeCode = Mid$(pEqTypeCode, 1, Len(pEqTypeCode) - 1)
      pQuotationPrice = Mid$(pQuotationPrice, 1, Len(pQuotationPrice) - 1)
      pRealPrice = Mid$(pRealPrice, 1, Len(pRealPrice) - 1)
      
         If Not SASDAddVar(gSaSc, pSASD_In, "F20_ORDER_NO", pF20OrderNo) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUANTITY", pQuntity) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "UNIT_ID", pUnitId) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "ORDER_DETAIL", pOrderDetail) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "EQ_TYPE_CODE", pEqTypeCode) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUOTATION_PRICE", pQuotationPrice) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "REAL_PRICE", pRealPrice) Then
            GoTo BEFORE_EXIT
         End If
      
      If Not SASDAddVar(gSaSc, pSASD_In, "D_REC_COUNT", lngRecordCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "TOTAL_PRICE", UnFormat_Number(CStr(pTotPriceIns), 2)) Then GoTo BEFORE_EXIT

   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      lngRecordCount = 0
      For i = 1 To mCArray_P.ItemCount
      
         lngRecordCount = lngRecordCount + 1
         
         If (mCArray_P(i, E_TYPE_GRD_DETAIL) = 1) Then
            pOrderDetail = pOrderDetail & mCArray_P(i, e_order_detail) & "|"
         Else
            pOrderDetail = pOrderDetail & "|"
         End If
         
          pF20OrderNo = pF20OrderNo & UnFormat_Number(mCArray_P(i, E_F20_ORDER_NO), 0) & "|"
          pQuntity = pQuntity & UnFormat_Number(mCArray_P(i, e_quantity), 0) & "|"
          pUnitId = pUnitId & mCArray_P(i, e_unit_id) & "|"
          pAssetOffEqID = pAssetOffEqID & mCArray_P(i, E_ASSET_OFF_EQ_ID) & "|"
          
         If mCArray_P(i, e_quotation_price) = "-" Then
            pQuotationPrice = pQuotationPrice & UnFormat_Number("0", 2) & "|"
         Else
            pQuotationPrice = pQuotationPrice & UnFormat_Number(mCArray_P(i, e_quotation_price), 2) & "|"
         End If
          
         If mCArray_P(i, E_REAL_PRICE) = "-" Then
            pRealPrice = pRealPrice & UnFormat_Number("0", 2) & "|"
         Else
            pRealPrice = pRealPrice & UnFormat_Number(mCArray_P(i, E_REAL_PRICE), 2) & "|"
         End If
         
         If mCArray_P(i, E_TOT_REAL_PRICE) = "-" Then
            pTotPriceIns = pTotPriceIns + 0
         Else
            pTotPriceIns = pTotPriceIns + val(UnFormat_Number(mCArray_P(i, E_TOT_REAL_PRICE), 2))
         End If
                  
      Next i
      
      pF20OrderNo = Mid$(pF20OrderNo, 1, (Len(pF20OrderNo) - 1))
      pQuntity = Mid$(pQuntity, 1, Len(pQuntity) - 1)
      pUnitId = Mid$(pUnitId, 1, Len(pUnitId) - 1)
      pOrderDetail = Mid$(pOrderDetail, 1, Len(pOrderDetail) - 1)
      pAssetOffEqID = Mid$(pAssetOffEqID, 1, Len(pAssetOffEqID) - 1)
      pQuotationPrice = Mid$(pQuotationPrice, 1, Len(pQuotationPrice) - 1)
      pRealPrice = Mid$(pRealPrice, 1, Len(pRealPrice) - 1)
      
         If Not SASDAddVar(gSaSc, pSASD_In, "F20_ORDER_NO", pF20OrderNo) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUANTITY", pQuntity) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "UNIT_ID", pUnitId) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "ORDER_DETAIL", pOrderDetail) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "ASSET_OFF_EQ_ID", pAssetOffEqID) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUOTATION_PRICE", pQuotationPrice) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "REAL_PRICE", pRealPrice) Then
            GoTo BEFORE_EXIT
         End If
      
      If Not SASDAddVar(gSaSc, pSASD_In, "P_REC_COUNT", lngRecordCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "TOTAL_PRICE", UnFormat_Number(CStr(pTotPriceIns), 2)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E11_InsF20", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, pSASD_Out) Then GoTo BEFORE_EXIT
'   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   
   mF20_No = pF20Data.sF20No
   
   E11_InsF20 = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSaSc, pSASD_In, pSASD_Out)
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E11_InsF20")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E11_UpdF20() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pData() As String
Dim pPartType As String
Dim lngRowCount As Long, lngColCount As Long
Dim lngRecordCount As Long
Dim cls As clsPipeData
Dim pF20Data As tF20Info
Dim i As Integer

Dim pF20OrderNo As String
Dim pQuntity As String
Dim pUnitId As String
Dim pOrderDetail As String
Dim pEqTypeCode As String
Dim pQuotationPrice As String
Dim pRealPrice As String
Dim pAssetOffEqID As String

Dim pTotPriceIns As Double

   E11_UpdF20 = False

   pSASD_In = gSaSc.SASDAlloc
   
    pF20OrderNo = ""
    pQuntity = ""
    pUnitId = ""
    pOrderDetail = ""
    pEqTypeCode = ""
    pQuotationPrice = ""
    pRealPrice = ""
    pAssetOffEqID = ""
      
      With pF20Data
      .sOrgID = gUser.org_id
      .sF20Id = Trim$(mF20Data.sF20Id)
      .sF20No = Trim$(txtF020_no.Text)
      .sF20Date = DateDMY2YMD(mskDate(0).Text)
      .sPartType = gCurrAppPartType
'      .sPartTypeDesc = SASDGetValue(gSaSc, pSASD_Out, "PART_TYPE_DESC")
      .sFromDesc = Trim$(txtFrom_org_name.Text)
      .sInForm = Trim$(txtInFrom.Text)
      .sConSignAddr = Trim$(txtConsignAddr.Text)
      .sProCreReason = Trim$(txtTambon.Text)
'      .sTotList = SASDGetValue(gSaSc, pSASD_Out, "TOT_LIST")
'      .sTotPrice = SASDGetValue(gSaSc, pSASD_Out, "TOT_PRICE")
'      .sDocStatus = SASDGetValue(gSaSc, pSASD_Out, "DOC_STATUS")
'      .sFlagRec = SASDGetValue(gSaSc, pSASD_Out, "FLAG_REC")
'      .sSTATUS = SASDGetValue(gSaSc, pSASD_Out, "STATUS")
'      .sStatusDesc = SASDGetValue(gSaSc, pSASD_Out, "STATUS_DESC")
      .sApprDate = DateDMY2YMD(mskDate(1).Text)
      .sApprName = Trim$(cboApprName.Text)
      .sApprPos = Trim$(txtApprPos.Text)
   
   
   
      If Not SASDClear(gSaSc, pSASD_In) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, pSASD_In, "ORG_ID", .sOrgID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "F20_ID", .sF20Id) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "F20_NO", .sF20No) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "F20_DATE", .sF20Date) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "FROM_DESC", .sFromDesc) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "INFORM", .sInForm) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "CONSIGN_ADDR", .sConSignAddr) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "PROCURE_REASON", .sProCreReason) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "APPR_DATE", .sApprDate) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "APPR_NAME", .sApprName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "APPR_POS", .sApprPos) Then GoTo BEFORE_EXIT
   End With
   
   pTotPriceIns = 0
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      lngRecordCount = 0
      For i = 1 To mCArray_E.ItemCount
      
         lngRecordCount = lngRecordCount + 1
         
         If (mCArray_E(i, D_TYPE_GRD_DETAIL) = 1) Then
            pOrderDetail = pOrderDetail & mCArray_E(i, D_ORDER_DETAIL) & "|"
         Else
            pOrderDetail = pOrderDetail & "|"
         End If
         
          pF20OrderNo = pF20OrderNo & UnFormat_Number(mCArray_E(i, D_F20_ORDER_NO), 0) & "|"
          pQuntity = pQuntity & UnFormat_Number(mCArray_E(i, D_QUANTITY), 0) & "|"
          pUnitId = pUnitId & mCArray_E(i, D_UNIT_ID) & "|"
          pEqTypeCode = pEqTypeCode & mCArray_E(i, D_EQ_TYPE_CODE) & "|"
          
         If mCArray_E(i, D_QUOTATION_PRICE) = "-" Then
            pQuotationPrice = pQuotationPrice & UnFormat_Number("0", 2) & "|"
         Else
            pQuotationPrice = pQuotationPrice & UnFormat_Number(mCArray_E(i, D_QUOTATION_PRICE), 2) & "|"
         End If
         
         If mCArray_E(i, D_REAL_PRICE) = "-" Then
            pRealPrice = pRealPrice & UnFormat_Number("0", 2) & "|"
         Else
            pRealPrice = pRealPrice & UnFormat_Number(mCArray_E(i, D_REAL_PRICE), 2) & "|"
         End If
         
         If mCArray_E(i, D_TOT_REAL_PRICE) = "-" Then
            pTotPriceIns = pTotPriceIns + 0
         Else
            pTotPriceIns = pTotPriceIns + val(UnFormat_Number(mCArray_E(i, D_TOT_REAL_PRICE), 2))
         End If
         
      Next i
      pF20OrderNo = Mid$(pF20OrderNo, 1, (Len(pF20OrderNo) - 1))
      pQuntity = Mid$(pQuntity, 1, Len(pQuntity) - 1)
      pUnitId = Mid$(pUnitId, 1, Len(pUnitId) - 1)
      pOrderDetail = Mid$(pOrderDetail, 1, Len(pOrderDetail) - 1)
      pEqTypeCode = Mid$(pEqTypeCode, 1, Len(pEqTypeCode) - 1)
      pQuotationPrice = Mid$(pQuotationPrice, 1, Len(pQuotationPrice) - 1)
      pRealPrice = Mid$(pRealPrice, 1, Len(pRealPrice) - 1)
      
         If Not SASDAddVar(gSaSc, pSASD_In, "F20_ORDER_NO", pF20OrderNo) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUANTITY", pQuntity) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "UNIT_ID", pUnitId) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "ORDER_DETAIL", pOrderDetail) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "EQ_TYPE_CODE", pEqTypeCode) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUOTATION_PRICE", pQuotationPrice) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "REAL_PRICE", pRealPrice) Then
            GoTo BEFORE_EXIT
         End If
      
      If Not SASDAddVar(gSaSc, pSASD_In, "D_REC_COUNT", lngRecordCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "TOTAL_PRICE", UnFormat_Number(CStr(pTotPriceIns), 2)) Then GoTo BEFORE_EXIT
      
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      lngRecordCount = 0
      For i = 1 To mCArray_P.ItemCount
      
         lngRecordCount = lngRecordCount + 1
         
         If (mCArray_P(i, E_TYPE_GRD_DETAIL) = 1) Then
            pOrderDetail = pOrderDetail & mCArray_P(i, e_order_detail) & "|"
         Else
            pOrderDetail = pOrderDetail & "|"
         End If
         
         pF20OrderNo = pF20OrderNo & UnFormat_Number(mCArray_P(i, E_F20_ORDER_NO), 0) & "|"
         pQuntity = pQuntity & UnFormat_Number(mCArray_P(i, e_quantity), 0) & "|"
         pUnitId = pUnitId & mCArray_P(i, e_unit_id) & "|"
         pAssetOffEqID = pAssetOffEqID & mCArray_P(i, E_ASSET_OFF_EQ_ID) & "|"
         
         If mCArray_P(i, e_quotation_price) = "-" Then
            pQuotationPrice = pQuotationPrice & UnFormat_Number("0", 2) & "|"
         Else
            pQuotationPrice = pQuotationPrice & UnFormat_Number(mCArray_P(i, e_quotation_price), 2) & "|"
         End If
          
         If mCArray_P(i, E_REAL_PRICE) = "-" Then
            pRealPrice = pRealPrice & UnFormat_Number("0", 2) & "|"
         Else
            pRealPrice = pRealPrice & UnFormat_Number(mCArray_P(i, E_REAL_PRICE), 2) & "|"
         End If
         
         If mCArray_P(i, E_TOT_REAL_PRICE) = "-" Then
            pTotPriceIns = pTotPriceIns + 0
         Else
            pTotPriceIns = pTotPriceIns + val(UnFormat_Number(mCArray_P(i, E_TOT_REAL_PRICE), 2))
         End If
         
      Next i
      
      pF20OrderNo = Mid$(pF20OrderNo, 1, (Len(pF20OrderNo) - 1))
      pQuntity = Mid$(pQuntity, 1, Len(pQuntity) - 1)
      pUnitId = Mid$(pUnitId, 1, Len(pUnitId) - 1)
      pOrderDetail = Mid$(pOrderDetail, 1, Len(pOrderDetail) - 1)
      pAssetOffEqID = Mid$(pAssetOffEqID, 1, Len(pAssetOffEqID) - 1)
      pQuotationPrice = Mid$(pQuotationPrice, 1, Len(pQuotationPrice) - 1)
      pRealPrice = Mid$(pRealPrice, 1, Len(pRealPrice) - 1)
      
         If Not SASDAddVar(gSaSc, pSASD_In, "F20_ORDER_NO", pF20OrderNo) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUANTITY", pQuntity) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "UNIT_ID", pUnitId) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "ORDER_DETAIL", pOrderDetail) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "ASSET_OFF_EQ_ID", pAssetOffEqID) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "QUOTATION_PRICE", pQuotationPrice) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, pSASD_In, "REAL_PRICE", pRealPrice) Then
            GoTo BEFORE_EXIT
         End If
      
      If Not SASDAddVar(gSaSc, pSASD_In, "P_REC_COUNT", lngRecordCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD_In, "TOTAL_PRICE", UnFormat_Number(CStr(pTotPriceIns), 2)) Then GoTo BEFORE_EXIT

   End If
   
   If Not CallService(gSaSc, "E11_UpdF20", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, pSASD_Out) Then GoTo BEFORE_EXIT
'   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   
   mF20_No = pF20Data.sF20No
   
   E11_UpdF20 = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSaSc, pSASD_In, pSASD_Out)
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E11_UpdF20")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E11_DelF20() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strRegOffEqDocID As String
   
   E11_DelF20 = False
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDAddVar(gSaSc, lngSin, "F20_ID", mF20Data.sF20Id) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E11_DelF20", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   'Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   
   E11_DelF20 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E11_DelF20")
   Err.Raise gErrhandler.LastErrNo, "DeleteRegOfficeEquipDoc", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสเครื่องจักร") Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function


Private Sub FillData()
On Error GoTo ErrHandle

   txtF020_no.Text = mF20Data.sF20No
   mskDate(0).Text = ThaiDate(mF20Data.sF20Date)
   txtFrom_org_name.Text = mF20Data.sFromDesc
   txtInFrom.Text = mF20Data.sInForm
   txtTambon.Text = mF20Data.sProCreReason
   txtConsignAddr.Text = mF20Data.sConSignAddr
   cboApprName.Text = mF20Data.sApprName
   txtApprPos.Text = mF20Data.sApprPos
   mskDate(1).Text = ThaiDate(mF20Data.sApprDate)
   
   If mF20Data.sStatusDesc = "" Then
      lblstatus.Caption = "สถานะ: รอดำเนินการ"
   Else
      lblstatus.Caption = "สถานะ: " & mF20Data.sStatusDesc
   End If
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle
   Dim Index As Long
   Index = cboTypeUtensils.listindex
   If Index < 0 Then GoTo BEFORE_EXIT
   If Index = 0 Then
      If grdData.row <= 0 Then
         GoTo BEFORE_EXIT
      End If
   Else
      If grdData2.row <= 0 Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Index = 0 Then
   
      txtMake_code.Text = mCArray_E(grdData.row, D_EQ_TYPE_CODE)
      
      If (mCArray_E(grdData.row, D_TYPE_GRD_DETAIL) = 1) Then
         txtInventory(Index).Text = mCArray_E(grdData.row, D_ORDER_DETAIL)
         txtMake_name.Text = mCArray_E(grdData.row, D_EQ_TYPE_NAME)
      Else
         txtInventory(Index).Text = ""
         txtMake_name.Text = mCArray_E(grdData.row, D_ORDER_DETAIL)
      End If
   
     txtQuantity(Index).Text = mCArray_E(grdData.row, D_QUANTITY)
     
      If mCArray_E(grdData.row, D_QUOTATION_PRICE) = "-" Then
         txtPrice_eva(Index).Text = FormatNumber("0", 2)
      Else
         txtPrice_eva(Index).Text = FormatNumber(mCArray_E(grdData.row, D_QUOTATION_PRICE), 2)
      End If
     
      If mCArray_E(grdData.row, D_REAL_PRICE) = "-" Then
         txtPrice(Index).Text = FormatNumber("0", 2)
      Else
         txtPrice(Index).Text = FormatNumber(mCArray_E(grdData.row, D_REAL_PRICE), 2)
      End If
      
      If mCArray_E(grdData.row, D_TOT_REAL_PRICE) = "-" Then
         txtTotPrice(Index).Text = FormatNumber("0", 2)
      Else
         txtTotPrice(Index).Text = FormatNumber(mCArray_E(grdData.row, D_TOT_REAL_PRICE), 2)
      End If
      
      If mCArray_E(grdData.row, D_TOT_QUOTATION_PRICE) = "-" Then
         txtTotPrice_eva(Index).Text = FormatNumber("0", 2)
      Else
         txtTotPrice_eva(Index).Text = FormatNumber(mCArray_E(grdData.row, D_TOT_QUOTATION_PRICE), 2)
      End If

      txtUnitCode(Index).Text = mCArray_E(grdData.row, D_UNIT_CODE)
      txtUnitName(Index).tag = mCArray_E(grdData.row, D_UNIT_ID)
      txtUnitName(Index).Text = mCArray_E(grdData.row, D_UNIT_NAME)
   Else
   
      txtAssetOffEqCode.Text = mCArray_P(grdData2.row, E_ASSET_OFF_EQ_CODE)
      
      If (mCArray_P(grdData2.row, E_TYPE_GRD_DETAIL) = 1) Then
         txtInventory(Index).Text = mCArray_P(grdData2.row, e_order_detail)
         txtAssetOffEqName.Text = mCArray_P(grdData2.row, E_ASSET_OFF_EQ_NAME)
      Else
         txtInventory(Index).Text = ""
         txtAssetOffEqName.Text = mCArray_P(grdData2.row, e_order_detail)
      End If
      
      txtAssetOffEqName.tag = mCArray_P(grdData2.row, E_ASSET_OFF_EQ_ID)
      txtOffEqTypeCode.Text = mCArray_P(grdData2.row, E_OFF_EQ_TYPE_CODE)
      txtOffEqTypeName.Text = mCArray_P(grdData2.row, E_OFF_EQ_TYPE_NAME)

      txtQuantity(Index).Text = mCArray_P(grdData2.row, e_quantity)
      
      If mCArray_P(grdData2.row, e_quotation_price) = "-" Then
         txtPrice_eva(Index).Text = FormatNumber("0", 2)
      Else
         txtPrice_eva(Index).Text = FormatNumber(mCArray_P(grdData2.row, e_quotation_price), 2)
      End If
      
      If mCArray_P(grdData2.row, E_REAL_PRICE) = "-" Then
         txtPrice(Index).Text = FormatNumber("0", 2)
      Else
         txtPrice(Index).Text = FormatNumber(mCArray_P(grdData2.row, E_REAL_PRICE), 2)
      End If

      If mCArray_P(grdData2.row, E_TOT_REAL_PRICE) = "-" Then
         txtTotPrice(Index).Text = FormatNumber("0", 2)
      Else
         txtTotPrice(Index).Text = FormatNumber(mCArray_P(grdData2.row, E_TOT_REAL_PRICE), 2)
      End If

      If mCArray_P(grdData2.row, e_tot_quotation_price) = "-" Then
         txtTotPrice_eva(Index).Text = FormatNumber("0", 2)
      Else
         txtTotPrice_eva(Index).Text = FormatNumber(mCArray_P(grdData2.row, e_tot_quotation_price), 2)
      End If

      txtUnitCode(Index).Text = mCArray_P(grdData2.row, e_unit_code)
      txtUnitName(Index).tag = mCArray_P(grdData2.row, e_unit_id)
      txtUnitName(Index).Text = mCArray_P(grdData2.row, e_unit_name)
   End If
   
 
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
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
Private Sub grdData2_SelectionChange()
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
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetOffEqCode_Change()
On Error GoTo ErrHandle
   
   txtAssetOffEqName.Text = ""
   txtAssetOffEqName.tag = ""
   txtOffEqTypeCode.Text = ""
   txtOffEqTypeName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetOffEqCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtAssetOffEqCode.Text, lblAssetOffEqCode.Caption, 1, 3, False, False) Then
      mLock.UnlockUI
      If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
         txtAssetOffEqCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchAssetOffEq Then
      mLock.UnlockUI
      If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
         txtAssetOffEqCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SearchAssetOffEq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
    
   Dim strAssetOffEqCode As String
   Dim strUseFlag As String
   
   Dim Rowcount As Integer
   Dim data(8) As String
   Dim tmp() As String
   Dim pData() As String
   Dim i, j As Long
   
   SearchAssetOffEq = False
   
   strServiceName = "A4_SrhAssetOffEq"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strAssetOffEqCode = Trim$(txtAssetOffEqCode.Text)
   strUseFlag = FLAG_Y
   
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_CODE_FROM", strAssetOffEqCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", strUseFlag) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, "รหัสครุภัณฑ์สำนักงาน") Then
      GoTo BEFORE_EXIT
   End If
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   data(1) = SASDGetValue(gSaSc, lngSout, "OFF_EQ_TYPE_CODE")
   data(2) = SASDGetValue(gSaSc, lngSout, "OFF_EQ_TYPE_NAME")
   data(3) = SASDGetValue(gSaSc, lngSout, "ASSET_OFF_EQ_CODE")
   data(4) = SASDGetValue(gSaSc, lngSout, "ASSET_OFF_EQ_NAME")
   data(5) = SASDGetValue(gSaSc, lngSout, "ASSET_USEFUL_LIFE")
   data(6) = SASDGetValue(gSaSc, lngSout, "UNIT_SHORT_NAME")
   data(7) = SASDGetValue(gSaSc, lngSout, "USE_FLAG")
   data(8) = SASDGetValue(gSaSc, lngSout, "ASSET_OFF_EQ_ID")
   
   If Rowcount > 1 Then
        ReDim tmp(Rowcount) As String
        ReDim pData(8, Rowcount) As String
        
        For i = 1 To 8
            tmp = Split(data(i), "|")
            For j = 0 To Rowcount - 1
                pData(i - 1, j) = tmp(j)
            Next
        Next
        
        Dim frmAssetOffEq As frmACCS425s
        
        Set frmAssetOffEq = New frmACCS425s
        Load frmAssetOffEq
        frmAssetOffEq.P_DATA(Rowcount) = pData
        frmAssetOffEq.Show vbModal
        
        If Not frmAssetOffEq.P_SELECTED Then
           GoTo BEFORE_EXIT
        End If
        
        txtOffEqTypeCode.Text = frmAssetOffEq.p_off_eq_type_code
        txtOffEqTypeName.Text = frmAssetOffEq.P_OFF_EQ_TYPE_NAME
        txtAssetOffEqCode.Text = frmAssetOffEq.p_asset_off_eq_code
        txtAssetOffEqName.Text = frmAssetOffEq.p_asset_off_eq_name
'        txtOffEqUsefulLife.Text = frmAssetOffEq.P_ASSET_USEFUL_LIFE
'        txtUnitShortName.Text = frmAssetOffEq.P_UNIT_SHORT_NAME
        txtAssetOffEqName.tag = frmAssetOffEq.p_asset_off_eq_id
         txtUnitCode(1).Text = ""
         txtUnitName(1).Text = frmAssetOffEq.P_UNIT_SHORT_NAME
   Else
        txtOffEqTypeCode.Text = GetDataSinglePipe(data(1))
        txtOffEqTypeName.Text = GetDataSinglePipe(data(2))
        txtAssetOffEqCode.Text = GetDataSinglePipe(data(3))
        txtAssetOffEqName.Text = GetDataSinglePipe(data(4))
         txtUnitCode(1).Text = ""
         txtUnitName(1).Text = GetDataSinglePipe(data(6))
'        txtOffEqUsefulLife.Text = GetDataSinglePipe(data(5))
        txtAssetOffEqName.tag = GetDataSinglePipe(data(8))
   End If
   

   Call LoadUnit(1)
   
   SearchAssetOffEq = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchAssetOffEq")
   Err.Raise gErrhandler.LastErrNo, "SearchAssetOffEq", gErrhandler.LastErrMsg
End Function

Private Sub txtF020_no_Change()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   If mScreenMasterMode.Mode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   m_is_txtF20NoChange = True
   mScreenMasterMode.Mode = Initial
   mScreenDetailMode.Mode = Initial
   
   Call Clear
   Call Clear_Detail
   
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call SetSubMode(mScreenDetailMode.Mode)
   
BEFORE_EXIT:
   m_is_txtF20NoChange = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF020_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF020_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mScreenMasterMode.Mode <> Initial And mScreenMasterMode.Mode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
'   If Not AccValidate_Lengh(txtDocNo.Text, lblDocNo.Caption, 1, 20, True, False) Then
'      mLock.UnlockUI
'      If txtDocNo.Enabled And txtDocNo.Visible Then
'         txtDocNo.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   If txtF020_no.Text = "" Then
      mLock.UnlockUI
      If txtF020_no.Enabled And txtF020_no.Visible Then
         txtF020_no.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mF20_No = txtF020_no.Text
   If Not E11_GetF20 Then
      mLock.UnlockUI
      If txtF020_no.Enabled And txtF020_no.Visible Then
         txtF020_no.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillData
   
   mScreenMasterMode.Mode = Ready
   mScreenDetailMode.Mode = Initial
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call SetSubMode(mScreenDetailMode.Mode)
   
   Call FillDetail

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF020_no_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_List_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Integer
   Dim row As Integer
   If Index = 0 Then
'      If MsgBox(GetMsg(Delete_Data_Confirm, "รายการครุภัณฑ์เครื่องจักรกล"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
'         GoTo BEFORE_EXIT
'      End If
      row = grdData.row
      mCArray_E.Remove (grdData.row)
   
      If mCArray_E.ItemCount = 0 Then
         Call Clear_Detail
      Else
         For i = 1 To mCArray_E.ItemCount
            mCArray_E(i, D_F20_ORDER_NO) = i
         Next i
      End If
   
      mCGridEx_E.Rebind
      Call Clear_Detail
      If grdData.Rowcount <= 0 Then
         cmdEdit_List(Index).Enabled = False
         cmdDelete_List(Index).Enabled = False
      Else
         grdData.row = row
         Call FillDetail
      End If
   ElseIf Index = 1 Then
      If MsgBox(GetMsg(Delete_Data_Confirm, "รายการครุภัณฑ์สำนักงาน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
      row = grdData2.row
      mCArray_P.Remove (grdData2.row)
   
      If mCArray_P.ItemCount = 0 Then
         Call Clear_Detail
      Else
         For i = 1 To mCArray_E.ItemCount
            mCArray_P(i, E_F20_ORDER_NO) = i
         Next i
      End If
   
      mCGridEx_P.Rebind
      Call Clear_Detail
      If grdData2.Rowcount <= 0 Then
         cmdEdit_List(Index).Enabled = False
         cmdDelete_List(Index).Enabled = False
      Else
         grdData2.row = row
         Call FillDetail
      End If
   End If
   
   mScreenDetailMode.Mode = Initial
   Call SetSubMode(mScreenDetailMode.Mode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPrice_chage(Index As Integer)
On Error GoTo ErrHandle

   txtTotPrice(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_eva_chage(Index As Integer)
On Error GoTo ErrHandle

   txtTotPrice_eva(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_eva_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_code_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtMake_name.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtMake_code.Text, lblMake_code.Caption, 1, 2, False, False) Then
      mLock.UnlockUI
      If txtMake_code.Enabled And txtMake_code.Visible Then
         txtMake_code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateEng_id(txtMake_code, txtMake_name, lblMake_code.Caption) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEng_id = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Sub txtPrice_Change(Index As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If
   
   Dim pQuantity As Double
   Dim price As Double
   pQuantity = 0
   price = 0
   If txtQuantity(Index).Text <> "" Then pQuantity = CDbl(txtQuantity(Index).Text)
   If txtPrice(Index).Text <> "" Then price = CDbl(txtPrice(Index).Text)
   txtTotPrice(Index).Text = FormatNumber(CStr(price * pQuantity), 2)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_eva_Change(Index As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If
   
   Dim pQuantity As Double
   Dim price As Double
   pQuantity = 0
   price = 0
   If txtQuantity(Index).Text <> "" Then pQuantity = CDbl(txtQuantity(Index).Text)
   If txtPrice_eva(Index).Text <> "" Then price = CDbl(txtPrice_eva(Index).Text)
   txtTotPrice_eva(Index).Text = FormatNumber(CStr(price * pQuantity), 2)

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_eva_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_eva_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim pQuantity As Double
   Dim price As Double
   pQuantity = 0
   price = 0
   If txtQuantity(Index).Text <> "" Then pQuantity = CDbl(txtQuantity(Index).Text)
   If txtPrice_eva(Index).Text <> "" Then price = CDbl(txtPrice_eva(Index).Text)
   txtTotPrice_eva(Index).Text = FormatNumber(CStr(price * pQuantity), 2)

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_eva_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim pQuantity As Double
   Dim price As Double
   pQuantity = 0
   price = 0
   If txtQuantity(Index).Text <> "" Then pQuantity = CDbl(txtQuantity(Index).Text)
   If txtPrice(Index).Text <> "" Then price = CDbl(txtPrice(Index).Text)
   txtTotPrice(Index).Text = FormatNumber(CStr(price * pQuantity), 2)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim Index As Integer
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer

   ValidateData = False

   Index = cboTypeUtensils.listindex
   
   If Len(Trim$(txtF020_no.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ใบเบิกเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF020_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่จัดทำ", , True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtFrom_org_name.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จาก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtFrom_org_name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtInFrom.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เรียน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtInFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboApprName.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้อนุมัติจัดหา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboApprName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtApprPos.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtApprPos.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate(1).Text, True, , "วันที่อนุมัติ", , True) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ", " วันที่อนุมัติ ", False, True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Index = 0 Then
      If grdData.Rowcount <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รายการครุภัณฑ์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtMake_code.SetFocus
         GoTo BEFORE_EXIT
      End If
   ElseIf Index = 1 Then
      If grdData2.Rowcount <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รายการครุภัณฑ์สำนักงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtAssetOffEqCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call cls.AddCombo(cboApprName)
   If Not cls.Validate Then
      ValidateData = False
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
Dim isFromSetFocus As Boolean
Dim Index As Integer
   ValidateDetail = False
   Index = cboTypeUtensils.listindex
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      If Len(Trim$(txtMake_code.Text)) > 0 And Len(Trim$(txtMake_name.Text)) = 0 Then
         If Not ValidateEng_id(txtMake_code, txtMake_name, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
      End If
      If Len(Trim$(txtMake_name.Text)) = 0 _
         And Len(Trim$(txtInventory(Index).Text)) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ต้องมี รายการสิ่งของหรือ รหัสประเภทเครื่องจักรกล อย่างใดอย่างหนึ่ง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtMake_code.SetFocus
         GoTo BEFORE_EXIT
      End If
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      If Len(Trim$(txtAssetOffEqCode.Text)) > 0 And Len(Trim$(txtAssetOffEqName.Text)) = 0 _
         And Len(Trim$(txtOffEqTypeName.Text)) = 0 Then
         If Not SearchAssetOffEq Then
            mLock.UnlockUI
            If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
            txtAssetOffEqCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      If (Len(Trim$(txtAssetOffEqName.Text)) = 0 And Len(Trim$(txtOffEqTypeName.Text)) = 0) _
         And Len(Trim$(txtInventory(Index).Text)) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รายการสิ่งของหรือ รหัสอ้างอิงครุภัณฑ์เครื่องใช้สำนักงาน อย่างใดอย่างหนึ่ง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtAssetOffEqCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtQuantity(Index).Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtQuantity(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If CLng(Trim$(txtQuantity(Index).Text)) <= 0 Then
      Call GetResMsg(0, "ข้อมูลจำนวน ต้องมากกว่า 0", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtQuantity(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtUnitCode(Index).Text)) = 0 Or Len(Trim$(txtUnitName(Index).Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หน่วยนับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtUnitCode(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPrice(Index).Text)) = 0 Then
      txtPrice(Index).Text = "0"
      txtTotPrice(Index).Text = "0"
   Else
      txtTotPrice(Index).Text = FormatNumber(CStr(CDbl(txtPrice(Index).Text) * CDbl(txtQuantity(Index).Text)), 2)
   End If
   
   If Len(Trim$(txtPrice_eva(Index).Text)) = 0 Then
      txtPrice_eva(Index).Text = "0"
      txtTotPrice_eva(Index).Text = "0"
   Else
      txtTotPrice_eva(Index).Text = FormatNumber(CStr(CDbl(txtPrice_eva(Index).Text) * CDbl(txtQuantity(Index).Text)), 2)
   End If
   
   ValidateDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdAssetOffEq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmAssetOffEq As frmACCS425s
   
   Set frmAssetOffEq = New frmACCS425s
   Load frmAssetOffEq
   frmAssetOffEq.Show vbModal
   
   If Not frmAssetOffEq.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtAssetOffEqCode.Text = frmAssetOffEq.p_asset_off_eq_code
   txtAssetOffEqName.Text = frmAssetOffEq.p_asset_off_eq_name
   txtAssetOffEqName.tag = frmAssetOffEq.p_asset_off_eq_id
   txtOffEqTypeCode.Text = frmAssetOffEq.p_off_eq_type_code
   txtOffEqTypeName.Text = frmAssetOffEq.P_OFF_EQ_TYPE_NAME
   txtUnitCode(1).Text = ""
   txtUnitName(1).Text = frmAssetOffEq.P_UNIT_SHORT_NAME
   
   Call LoadUnit(1)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAssetOffEq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_Change(Index As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If
   
   Dim pQuantity As Double
   Dim price As Double
   Dim price_eva As Double
   pQuantity = 0
   price = 0
   price_eva = 0
   If txtQuantity(Index).Text <> "" Then pQuantity = CDbl(txtQuantity(Index).Text)
   If txtPrice(Index).Text <> "" Then price = CDbl(txtPrice(Index).Text)
   If txtPrice_eva(Index).Text <> "" Then price_eva = CDbl(txtPrice_eva(Index).Text)
   
   txtTotPrice_eva(Index).Text = FormatNumber(CStr(price_eva * pQuantity), 2)
   txtTotPrice(Index).Text = FormatNumber(CStr(price * pQuantity), 2)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitCode_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtUnitName(Index).Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cboApprName_Change()
On Error GoTo ErrHandle
   txtApprPos.Text = cboApprName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName4_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboApprName_Click()
On Error GoTo ErrHandle

   txtApprPos.Text = cboApprName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName4_Click", gErrhandler.LastErrMsg
End Sub

Private Sub loadGOfficer()
On Error GoTo ErrHandle
   Dim arr1() As String
   Dim arr2() As String
   Dim ctrl As control
   Dim i As Long
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
   arr1 = gCboOfficer.gArrayText1
   arr2 = gCboOfficer.gArrayText2
   For i = 0 To gCboOfficer.ListCount - 1
      cboApprName.AddItemData arr1(i), arr2(i)
      cboApprName.LockLevel = cbsOffice
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadGOfficer")
   Err.Raise gErrhandler.LastErrNo, "loadGOfficer", gErrhandler.LastErrMsg
End Sub

Private Sub txtUnitCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtUnitCode.Item(Index).Text, lblUnitCode.Caption, 1, 3, True, False) Then
      mLock.UnlockUI
      If txtUnitCode.Item(Index).Enabled And txtUnitCode.Item(Index).Visible Then
         txtUnitCode.Item(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadUnit(Index) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadUnit(Index As Integer) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData

Dim sOption As String
   
   LoadUnit = False
   
   sOption = "2"
   
   mCArray_unit.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "UNIT_CODE", txtUnitCode(Index).Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "UNIT_SHORT_NAME", txtUnitName(Index).Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A4_LstUnit", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   Set cls = New clsPipeData
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   With cls
      If Not .init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_UNIT_LNAME, "UNIT_NAME")
      Call .SetValue(CONST_UNIT_SNAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_REMARK, "REMARK")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATE, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATE, "UPDATE_DATETIME")
      
      For i = 1 To Rowcount
         pData(CONST_NO) = i
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         pData(CONST_UNIT_SNAME) = .GetValue(CONST_UNIT_SNAME)
         pData(CONST_UNIT_LNAME) = .GetValue(CONST_UNIT_LNAME)
         pData(CONST_REMARK) = .GetValue(CONST_REMARK)
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATE) = ThaiDate(.GetValue(CONST_CREATE_DATE))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATE) = ThaiDate(.GetValue(CONST_UPDATE_DATE))
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         If txtUnitCode(Index).Text = pData(CONST_UNIT_CODE) Then
            txtUnitName(Index).Text = pData(CONST_UNIT_SNAME)
            txtUnitName(Index).tag = pData(CONST_UNIT_ID)
            i = Rowcount
         ElseIf txtUnitName(Index).Text = pData(CONST_UNIT_SNAME) Then
            txtUnitCode(Index).Text = pData(CONST_UNIT_CODE)
            txtUnitName(Index).tag = pData(CONST_UNIT_ID)
            i = Rowcount
         End If
      Next i
      
   End With
   
   LoadUnit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadUnit")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

