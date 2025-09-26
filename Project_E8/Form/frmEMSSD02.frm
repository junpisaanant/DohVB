VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSSD02 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8085
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12285
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8085
   ScaleWidth      =   12285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   30
      TabIndex        =   66
      Top             =   6735
      Width           =   11670
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   30
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   31
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   32
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8925
         TabIndex        =   35
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   33
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5850
         TabIndex        =   34
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10320
         TabIndex        =   37
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10320
         TabIndex        =   36
         Top             =   0
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   30
      TabIndex        =   38
      Top             =   -90
      Width           =   11670
      Begin VB.CommandButton cmdFindDocNo 
         Caption         =   "..."
         Height          =   315
         Left            =   7650
         TabIndex        =   1
         Top             =   270
         Width           =   375
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   39
         Top             =   6360
         Width           =   11310
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3690
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9405
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   810
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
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
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8010
            TabIndex        =   43
            Top             =   45
            Width           =   1365
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5355
            TabIndex        =   42
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -270
            TabIndex        =   41
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2520
            TabIndex        =   40
            Top             =   45
            Width           =   1140
         End
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   5850
         TabIndex        =   0
         Top             =   270
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         BackColor       =   &H00F6CB8E&
         ForeColor       =   &H80000008&
         Height          =   5265
         Left            =   30
         TabIndex        =   52
         Top             =   990
         Width           =   11595
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   9690
            Picture         =   "frmEMSSD02.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   3870
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   330
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   4290
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   330
            Width           =   3315
            _ExtentX        =   5847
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   3150
            TabIndex        =   3
            Top             =   330
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtTelNumber 
            Height          =   315
            Left            =   8520
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   330
            Width           =   2325
            _ExtentX        =   4101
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtNoteDocNo 
            Height          =   315
            Left            =   3150
            TabIndex        =   10
            Top             =   690
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtInform 
            Height          =   315
            Left            =   3150
            TabIndex        =   14
            Top             =   1050
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtCommitteeTypeName 
            Height          =   315
            Left            =   3150
            TabIndex        =   16
            Top             =   1410
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtFind 
            Height          =   315
            Left            =   3150
            TabIndex        =   18
            Top             =   1770
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   3150
            TabIndex        =   20
            Top             =   2130
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtDocName 
            Height          =   315
            Left            =   5490
            TabIndex        =   21
            Top             =   2130
            Width           =   5325
            _ExtentX        =   9393
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
            DisableBorderColor=   14737632
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   8520
            TabIndex        =   11
            Top             =   690
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboSignName 
            Height          =   315
            Left            =   8220
            TabIndex        =   24
            Top             =   2850
            Width           =   2585
            _ExtentX        =   4551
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
         Begin EMS.SmartTextBox txtSignPos 
            Height          =   315
            Left            =   8220
            TabIndex        =   25
            Top             =   3240
            Width           =   2585
            _ExtentX        =   4551
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
            DisableBorderColor=   14737632
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึกข้อความ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6990
            TabIndex        =   64
            Top             =   720
            Width           =   1470
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6330
            TabIndex        =   63
            Top             =   2895
            Width           =   1860
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7140
            TabIndex        =   62
            Top             =   3255
            Width           =   1050
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตาม"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   15
            Left            =   5070
            TabIndex        =   61
            Top             =   2160
            Width           =   360
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "รายการ"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   14
            Left            =   4230
            TabIndex        =   60
            Top             =   2160
            Width           =   990
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนรายการ"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   13
            Left            =   1980
            TabIndex        =   59
            Top             =   2160
            Width           =   1050
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "พบว่า"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   12
            Left            =   1980
            TabIndex        =   58
            Top             =   1800
            Width           =   1050
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จากผลการตรวจสอบของคณะกรรมการ"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   11
            Left            =   240
            TabIndex        =   57
            Top             =   1440
            Width           =   2790
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เรียน"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   10
            Left            =   1980
            TabIndex        =   56
            Top             =   1080
            Width           =   1050
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึกข้อความ"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   9
            Left            =   1110
            TabIndex        =   55
            Top             =   720
            Width           =   1920
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "โทร"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   8
            Left            =   7560
            TabIndex        =   54
            Top             =   360
            Width           =   900
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนราชการ"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   7
            Left            =   2130
            TabIndex        =   53
            Top             =   360
            Width           =   900
         End
      End
      Begin VB.Frame Frame4 
         Appearance      =   0  'Flat
         BackColor       =   &H00F6CB8E&
         ForeColor       =   &H80000008&
         Height          =   5265
         Left            =   30
         TabIndex        =   44
         Top             =   990
         Width           =   11595
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   5670
            Picture         =   "frmEMSSD02.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   510
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   4500
            TabIndex        =   7
            Top             =   510
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboCommitte1 
            Height          =   315
            Left            =   4500
            TabIndex        =   13
            Top             =   870
            Width           =   4425
            _ExtentX        =   7805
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
         Begin EMS.SmartTextBox txtPosition1 
            Height          =   315
            Left            =   4500
            TabIndex        =   15
            Top             =   1260
            Width           =   4425
            _ExtentX        =   7805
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
         Begin EMS.ComboSelect cboCommitte2 
            Height          =   315
            Left            =   4500
            TabIndex        =   17
            Top             =   1620
            Width           =   4425
            _ExtentX        =   7805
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
         Begin EMS.SmartTextBox txtPosition2 
            Height          =   315
            Left            =   4500
            TabIndex        =   19
            Top             =   2010
            Width           =   4425
            _ExtentX        =   7805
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
         Begin EMS.ComboSelect cboCommitte3 
            Height          =   315
            Left            =   4500
            TabIndex        =   22
            Top             =   2370
            Width           =   4425
            _ExtentX        =   7805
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
         Begin EMS.SmartTextBox txtPosition3 
            Height          =   315
            Left            =   4500
            TabIndex        =   23
            Top             =   2760
            Width           =   4425
            _ExtentX        =   7805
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   8190
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   510
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   0
            Left            =   6810
            TabIndex        =   67
            Top             =   540
            Width           =   1350
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง "
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   6
            Left            =   3795
            TabIndex        =   51
            Top             =   2790
            Width           =   645
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง "
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   5
            Left            =   3795
            TabIndex        =   50
            Top             =   2040
            Width           =   645
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง "
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   1
            Left            =   3795
            TabIndex        =   49
            Top             =   1290
            Width           =   645
         End
         Begin VB.Label lblEstDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แต่งตั้งคณะกรรมการฯ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   2535
            TabIndex        =   48
            Top             =   540
            Width           =   1905
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประธานคณะกรรมการสอบหาข้อเท็จจริง "
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   2
            Left            =   1695
            TabIndex        =   47
            Top             =   915
            Width           =   2745
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กรรมการสอบหาข้อเท็จจริง "
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   3
            Left            =   2565
            TabIndex        =   46
            Top             =   2430
            Width           =   1875
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กรรมการสอบหาข้อเท็จจริง "
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   4
            Left            =   2565
            TabIndex        =   45
            Top             =   1650
            Width           =   1875
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   465
         Left            =   30
         TabIndex        =   2
         Top             =   630
         Width           =   10035
         _ExtentX        =   17701
         _ExtentY        =   820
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
      Begin VB.Label lblJN5No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงถึงเลขที่ จน.5"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   4425
         TabIndex        =   65
         Top             =   315
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSSD02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD02"
Private Const SCREEN_ID = "EMSSD02"
Private Const TITLE_NAME = "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"

Private Const CONST_IN_BUDGET = "F"
Private Const CONST_OUT_BUDGET = "B"

Private Const CONST_SERVICE_OPT_DEL = "D"
Private Const CONST_SERVICE_OPT_INS = "A"
Private Const CONST_SERVICE_OPT_UPD = "E"
Private Const CONST_SERVICE_OPT_GET_SHOW = "S"
Private Const CONST_SERVICE_OPT_GET_ADD = "A"
Private Const CONST_EST_DATE = 0
Private Const CONST_NOTE_DOC_DATE = 1

Private Enum DateIndex
   JN6_EST_DATE = 0 'วันที่แต่งตั้งคณะกรรมการ
   NOTE_DOC_DATE 'วันที่บันทึกข้อความ
End Enum

Private iMode As Enum_ScrMode
Private mJN5_ID As String
Private mJN5_DocNo As String
Private mFlagYearly As String

Public Event UnloadForm()

Private mObjectCode As String
Private mProductType As String

Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

Public Property Let ProductType(pValue As String)
   mProductType = pValue
End Property

' ------------------------------------------
' SERVICE CALLER
' ------------------------------------------
Private Function LoadData(sServiceOption As String) As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim mServiceName As String
   Dim sTempData As String
   
   LoadData = False
   
   mServiceName = "E13_GetJN6Committee"
   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   
   If mJN5_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   ElseIf mJN5_DocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5_DocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding bug mJN5_ID && mJN5_DocNo are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mJN5_ID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   txtDocNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   sTempData = SASDGetValue(gSaSc, lngSout, "ORG_CODE") & "-" & SASDGetValue(gSaSc, lngSout, "ORG_SUBCODE")

   If sTempData <> "" Then
      mskOrgCode.Text = sTempData
   Else
      mskOrgCode.Text = gConstOrgAddressFormat
   End If

   mskOrgCode.tag = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   txtOrgName.Text = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   txtTelNumber.Text = SASDGetValue(gSaSc, lngSout, "ORG_TEL")
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mFlagYearly = SASDGetValue(gSaSc, lngSout, "FLAG_YEARLY")
   
   mskDate(CONST_EST_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_ESTABLISH_DATE"), , True)
   
   cboCommitte1.Text = SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME1")
   txtPosition1.Text = SASDGetValue(gSaSc, lngSout, "JN6_POSITION1")
   cboCommitte2.Text = SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME2")
   txtPosition2.Text = SASDGetValue(gSaSc, lngSout, "JN6_POSITION2")
   cboCommitte3.Text = SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME3")
   txtPosition3.Text = SASDGetValue(gSaSc, lngSout, "JN6_POSITION3")
   txtNoteDocNo.Text = SASDGetValue(gSaSc, lngSout, "NOTE_DOC_NO")
   mskDate(CONST_NOTE_DOC_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "NOTE_DOC_DATE"), , True)

   txtInform.Text = SASDGetValue(gSaSc, lngSout, "INFORM")
   txtCommitteeTypeName.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE_TYPE_NAME")
   
   txtFind.Text = SASDGetValue(gSaSc, lngSout, "FIND")
   txtQuantity.Text = SASDGetValue(gSaSc, lngSout, "QUANTITY")
   txtDocName.Text = SASDGetValue(gSaSc, lngSout, "DOC_NAME")
   cboSignName.Text = SASDGetValue(gSaSc, lngSout, "SIGN_NAME")
   txtSignPos.Text = SASDGetValue(gSaSc, lngSout, "SIGN_POS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "JN6_CM_CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "JN6_CM_UPDATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_CM_CREATE_DATETIME"))
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_CM_UPDATE_DATETIME"))
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddCommonVars(gSaSc As SASc_5, lngSin As Long) As Boolean
   On Error GoTo ErrHandle

   Dim sOrgId As String
   Dim sEstablishDate As String
   Dim sCommitteName1 As String
   Dim sCommitteName2 As String
   Dim sCommitteName3 As String
   Dim sPosition1 As String
   Dim sPosition2 As String
   Dim sPosition3 As String
   Dim sNoteDocNo As String
   Dim sNoteDocDate As String
   Dim sInform As String
   Dim sCommitteeTypeName As String
   Dim sFind As String
   Dim sQuantity As String
   Dim sDocName As String
   Dim sSignName As String
   Dim sSignPos As String
   Dim sMsgThai As String
   Dim sData As String
   
   AddCommonVars = False
   
   sOrgId = mskOrgCode.tag
   sEstablishDate = DateDMY2YMD(Trim$(mskDate(DateIndex.JN6_EST_DATE).Text))
   sCommitteName1 = Trim$(cboCommitte1.Text)
   sCommitteName2 = Trim$(cboCommitte2.Text)
   sCommitteName3 = Trim$(cboCommitte3.Text)
   sPosition1 = Trim$(txtPosition1.Text)
   sPosition2 = Trim$(txtPosition2.Text)
   sPosition3 = Trim$(txtPosition3.Text)
   sNoteDocNo = Trim$(txtNoteDocNo.Text)
   sNoteDocDate = DateDMY2YMD(Trim$(mskDate(DateIndex.NOTE_DOC_DATE).Text))
   sInform = Trim$(txtInform.Text)
   sCommitteeTypeName = Trim$(txtCommitteeTypeName.Text)
   sFind = Trim$(txtFind.Text)
   sQuantity = Replace(Trim$((txtQuantity.Text)), ",", "")
   sDocName = Trim$(txtDocName.Text)
   sSignName = Trim$(cboSignName.Text)
   sSignPos = Trim$(txtSignPos.Text)

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_ESTABLISH_DATE", sEstablishDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_COMMITTEE_NAME1", sCommitteName1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_COMMITTEE_NAME2", sCommitteName2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_COMMITTEE_NAME3", sCommitteName3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_POSITION1", sPosition1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_POSITION2", sPosition2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_POSITION3", sPosition3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_DOC_NO", sNoteDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_DOC_DATE", sNoteDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INFORM", sInform) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE_TYPE_NAME", sCommitteeTypeName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FIND", sFind) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "QUANTITY", sQuantity) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NAME", sDocName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SIGN_NAME", sSignName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SIGN_POS", sSignPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   AddCommonVars = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonVars")
   Err.Raise gErrhandler.LastErrNo, "AddCommonVars", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   InsertData = False
   
   mServiceName = "E13_UpdJN6Committee"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPT_INS) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   UpdateData = False
   
   mServiceName = "E13_UpdJN6Committee"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPT_UPD) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   DeleteData = False
   
   mServiceName = "E13_UpdJN6Committee"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPT_DEL) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

' ------------------------------------------
' END OF SERVICE CALLER
' ------------------------------------------
Private Sub ClearScreen(bClearJN5_ID As Boolean, Optional bClearDocNo As Boolean = False)
   On Error GoTo ErrHandle

   'txt อ้างอิงถึงเลขที่ จน.5
   If bClearJN5_ID Then
      mJN5_ID = ""
   End If

   If bClearDocNo Then
      txtDocNo.Text = ""
   End If

   mJN5_DocNo = ""
   ' Tab 1 -----------------------------------
   txtBudgetYear.Text = ""
   mskDate(DateIndex.JN6_EST_DATE).Text = gConstMskDate
   cboCommitte1.Text = ""
   txtPosition1.Text = ""
   cboCommitte2.Text = ""
   txtPosition2.Text = ""
   cboCommitte3.Text = ""
   txtPosition3.Text = ""
   'Tab 2 -----------------------------------
   mskOrgCode.Text = gConstOrgAddressFormat
   mskOrgCode.tag = ""
   txtOrgName.Text = ""
   txtTelNumber.Text = ""
   mskDate(DateIndex.NOTE_DOC_DATE).Text = gConstMskDate
   txtNoteDocNo.Text = ""
   txtInform.Text = ""
   txtCommitteeTypeName.Text = ""
   txtFind.Text = ""
   txtQuantity.Text = ""
   txtDocName.Text = ""
   cboSignName.Text = ""
   txtSignPos.Text = ""
   ' ----------------------------------------
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = mObjectCode
   
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdPrint.tag = gE8_CMD_PRINT
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFindDocNo.tag = gE8_CMD_SERACH
   
   Call SetTagPermission(Me, mObjectCode, True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub InitTab()
   On Error GoTo ErrHandle

   stbDetail.AddMenu ("คณะกรรมการ")
   stbDetail.AddMenu ("รายละเอียดบันทึกข้อความ")
   stbDetail.ShowMenu

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitTab")
   Err.Raise gErrhandler.LastErrNo, "InitTab", gErrhandler.LastErrMsg
End Sub

Private Function SetLocalMode(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle

   stbDetail.Selected(0) = True
   Select Case enScrMode
      Case Enum_ScrMode.Initial, Enum_ScrMode.Ready
         txtDocNo.Locked = False
         cmdFindDocNo.enabled = cBoolTag(cmdFindDocNo.tag)
         
         'Tab 1 -------------------
         mskDate(DateIndex.JN6_EST_DATE).enabled = False
         cmdCalen(DateIndex.JN6_EST_DATE).enabled = False
         txtBudgetYear.enabled = False
         cboCommitte1.enabled = False
         txtPosition1.Locked = True
         cboCommitte2.enabled = False
         txtPosition2.Locked = True
         cboCommitte3.enabled = False
         txtPosition3.Locked = True
         
         'Tab 2 -------------------
         mskOrgCode.enabled = False
         cmdFindOrg.enabled = False
         txtOrgName.Locked = True
         txtNoteDocNo.Locked = True
         mskDate(DateIndex.NOTE_DOC_DATE).enabled = False
         cmdCalen(DateIndex.NOTE_DOC_DATE).enabled = False
         txtInform.Locked = True
         txtCommitteeTypeName.Locked = True
         txtFind.Locked = True
         txtQuantity.Locked = True
         txtDocName.Locked = True
         cboSignName.enabled = False
         txtSignPos.Locked = True
      Case Enum_ScrMode.Add, Enum_ScrMode.Edit

         If enScrMode = Edit Then
            txtDocNo.Locked = True
            cmdFindDocNo.enabled = False
         ElseIf enScrMode = Add Then
            txtDocNo.Locked = False
            cmdFindDocNo.enabled = True
         End If

         'Tab 1 -------------------
         mskDate(DateIndex.JN6_EST_DATE).enabled = True
         cmdCalen(DateIndex.JN6_EST_DATE).enabled = True
         txtBudgetYear.Locked = True
         cboCommitte1.enabled = True
         txtPosition1.Locked = False
         cboCommitte2.enabled = True
         txtPosition2.Locked = False
         cboCommitte3.enabled = True
         txtPosition3.Locked = False
         
         'Tab 2 -------------------
         mskOrgCode.enabled = False
         cmdFindOrg.enabled = False
         txtOrgName.Locked = True
         txtNoteDocNo.Locked = False
         mskDate(DateIndex.NOTE_DOC_DATE).enabled = True
         cmdCalen(DateIndex.NOTE_DOC_DATE).enabled = True
         txtInform.Locked = False
         txtCommitteeTypeName.Locked = False
         txtFind.Locked = False
         txtQuantity.Locked = False
         txtDocName.Locked = False
         cboSignName.enabled = True
         txtSignPos.Locked = False
   End Select

   txtTelNumber.enabled = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopupJN5()
   On Error GoTo ErrHandle
   
   Dim frmSearch As frmEMSSD01s
   Dim sSearchOption As String
   Dim sServiceOption As String

   If iMode = Add Then
      sSearchOption = "" ' ทั้งหมด
      sServiceOption = CONST_SERVICE_OPT_GET_ADD
   Else
      sSearchOption = "A" ' แต่งตั้งคณะกรรมการแล้ว
      sServiceOption = CONST_SERVICE_OPT_GET_SHOW
   End If

   Set frmSearch = New frmEMSSD01s
   frmSearch.gSearchOption = sSearchOption
   frmSearch.PRODUCT_TYPE = mProductType
   frmSearch.show vbModal

   If Not frmSearch.gDialogResult = vbOK Then GoTo BEFORE_EXIT
   mJN5_ID = frmSearch.JN5_ID

   If Not LoadData(sServiceOption) Then GoTo BEFORE_EXIT
   If iMode <> Add Then
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)
   End If

   mLock.UnlockUI
   stbDetail.Selected(0) = True

   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

BEFORE_EXIT:
   Unload frmSearch
   Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Unload frmSearch
   Set frmSearch = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupJN5")
   MsgBox gErrhandler.LastErrMsg

   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Function Validate_DocNo() As Boolean
   On Error GoTo ErrHandle

   Validate_DocNo = False

   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อ้างถึงเลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True

      If txtDocNo.enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_Data() As Boolean
   On Error GoTo ErrHandle

   Dim sData As String
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   Validate_Data = False

   If iMode = Add Then
      If Not Validate_DocNo Then GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_EST_DATE).Text, True, , lblEstDate.Caption, True) Then
      mLock.UnlockUI
      With mskDate(CONST_EST_DATE)
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   ElseIf Not Validate_Date_InBudgetYear(mskDate(CONST_EST_DATE).Text, txtBudgetYear.Text) Then
      mLock.UnlockUI
      With mskDate(CONST_EST_DATE)
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitte1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With cboCommitte1
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With txtPosition1
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitte2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With cboCommitte2
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With txtPosition2
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitte3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With cboCommitte3
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitte1.Text) = Trim$(cboCommitte2.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการสอบหาข้อเท็จจริงซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With cboCommitte2
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitte1.Text) = Trim$(cboCommitte3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการสอบหาข้อเท็จจริงซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With cboCommitte3
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitte2.Text) = Trim$(cboCommitte3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการสอบหาข้อเท็จจริงซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With cboCommitte2
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      With txtPosition3
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If val(Trim(txtQuantity.Text)) < 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " จำนวนต้องมีค่ามากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      With txtQuantity
        If .Visible And .enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate.Item(1).Text, False, , Label2.Caption, , False) Then
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      GoTo BEFORE_EXIT
   End If

   Call cls.AddCombo(cboCommitte1)
   Call cls.AddCombo(cboCommitte2)
   Call cls.AddCombo(cboCommitte3)
   Call cls.AddCombo(cboSignName)

   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub cmdCalen_Click(Index As Integer)
   On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   If mskDate(Index).Text <> gConstMskDate Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      mskDate(Index).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg

   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim pScreenNO As String
   
   If mProductType = "O" Then
        pScreenNO = SCREEN_ID
   Else
        pScreenNO = "EMSSD17"
   End If
   

   Call Refresh_Tab_Control(Me)
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = pScreenNO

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

   If Not mLock.lockUI Then
      Exit Sub
   End If

   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   Call InitTab
   
   Me.Frame3.Visible = False
   Me.Frame4.Visible = True
   
   stbDetail.ShowMenu
   stbDetail.Selected(0) = True
   
   cboCommitte1.Clone = gCboOfficer
   cboCommitte2.Clone = gCboOfficer
   cboCommitte3.Clone = gCboOfficer
   cboSignName.Clone = gCboOfficer
   cboCommitte1.LockLevel = cbsOffice
   cboCommitte2.LockLevel = cbsOffice
   cboCommitte3.LockLevel = cbsOffice
   
   cboSignName.LockLevel = cbsOffice
   
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame4.BackColor = COLOR_TAB_PANEL
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Dim i As Integer
   For i = 0 To cmdCalen.count - 1
      cmdCalen.Item(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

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

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSSD02 Is Nothing Then Set frmEMSSD02 = Nothing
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtAd As SmartTextBox)
   On Error GoTo ErrHandle

   Dim Frm As frmEMSS815
   Dim sOrgCode As String
   Set Frm = New frmEMSS815
   Frm.gAMPHUR_LEVEL = "Y"
   Frm.gService_Type = gUser.Org_Level
   Frm.gService_Option = gOrgIntType.Internal
   Frm.gWITH_IN_ORG_LOGIN = FLAG_N
   Frm.gINCLUDE_SUB_ORG = FLAG_Y
   Frm.gCase = gConstCaseE8_EMSS805
   Frm.gSCREEN_ID = "EMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.show vbModal

   If Not Frm.SelectCancel Then
      sOrgCode = Frm.gORG_CODE
      sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
      mskAd.Text = sOrgCode
      mskAd.tag = Frm.gORG_ID
      txtAd.Text = Frm.gOrg_Name
      mLock.UnlockUI

      If mskAd.enabled Then mskAd.SetFocus
   End If

   Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitte1_Change()
   txtPosition1.Text = cboCommitte1.Text2
End Sub

Private Sub cboCommitte1_Click()
   txtPosition1.Text = cboCommitte1.Text2
End Sub

Private Sub cboCommitte2_Change()
   txtPosition2.Text = cboCommitte2.Text2
End Sub

Private Sub cboCommitte2_Click()
   txtPosition2.Text = cboCommitte2.Text2
End Sub

Private Sub cboCommitte3_Change()
   txtPosition3.Text = cboCommitte3.Text2
End Sub

Private Sub cboCommitte3_Click()
   txtPosition3.Text = cboCommitte3.Text2
End Sub

Private Sub cboSignName_Change()
   txtSignPos.Text = cboSignName.Text2
End Sub

Private Sub cboSignName_Click()
   txtSignPos.Text = cboSignName.Text2
End Sub

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearScreen(True, True)
   iMode = Add
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True

   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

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

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearScreen(False)

   If iMode = Add Then
      iMode = Initial
      Call ClearScreen(True, True)
   ElseIf iMode = Edit Then

      If Not LoadData(CONST_SERVICE_OPT_GET_SHOW) Then GoTo BEFORE_EXIT
      iMode = Ready
   End If

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True

   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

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

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, "คณะกรรมการสอบหาข้อเท็จจริง"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   mLock.UnlockUI

   If Not DeleteData() Then GoTo BEFORE_EXIT
   Call ClearScreen(True, True)
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   stbDetail.Selected(0) = True

   If txtDocNo.enabled Then txtDocNo.SetFocus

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

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True

   If mskDate.Item(0).Visible And mskDate.Item(0).enabled Then
      mskDate.Item(0).SetFocus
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

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   Unload Me
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg

   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdFindDocno_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopupJN5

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

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

      Dim mVSP As SVSP
      Dim sDataCommitte As clsCommitte
      Dim sDataNoteHeader As clsNoteHeader
      Dim mReport As ClsRptEMSFD02
      Set mReport = New ClsRptEMSFD02
   
      Set sDataCommitte = New clsCommitte
      Set sDataNoteHeader = New clsNoteHeader
   
      If Not initCommitte(sDataCommitte, sDataNoteHeader, "S") Then
         GoTo BEFORE_EXIT
      End If
   
      mReport.C_FORM_NUMBER = "EMSSD02"
   
      Dim Frm As frmSelectNumType
      Set Frm = New frmSelectNumType
      Frm.show vbModal
      If Not Frm.P_SELECTED Then GoTo BEFORE_EXIT
      mReport.C_THAI_NUMBER = Frm.P_NUM_TYPE_THAI
   
      Load frmPreview
      Set mVSP = frmPreview.mSVSP
      Set mReport.SetVsp = mVSP
      Set mReport.SetCommitte = sDataCommitte
      Set mReport.SetNoteHeader = sDataNoteHeader
      If mReport.ShowData Then
         Call Openform_Child(frmPreview, frmMain.hwnd, True)
      End If
      Set mVSP = Nothing
      Set mReport = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintMin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function initCommitte(ByRef sDataCommitte As clsCommitte, ByRef sDataNoteHeader As clsNoteHeader, ByRef sServiceOption As String)
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim mServiceName As String
   Dim sTempData As String
   
   initCommitte = False
   
   mServiceName = "E13_GetJN6Committee"
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   
   If mJN5_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   ElseIf mJN5_DocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5_DocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding bug mJN5_ID && mJN5_DocNo are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   
   
'   sTempData = SASDGetValue(gSaSc, lngSout, "ORG_CODE") & "-" & SASDGetValue(gSaSc, lngSout, "ORG_SUBCODE")
'   If sTempData <> "" Then
'      mskOrgCode.Text = sTempData
'   Else
'      mskOrgCode.Text = gConstOrgAddressFormat
'   End If

   
   sDataNoteHeader.OrgName = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   sDataNoteHeader.OrgTel = SASDGetValue(gSaSc, lngSout, "ORG_TEL")
   sDataNoteHeader.DocNo = SASDGetValue(gSaSc, lngSout, "NOTE_DOC_NO")
   sDataNoteHeader.DocDate = Trim$(SASDGetValue(gSaSc, lngSout, "NOTE_DOC_DATE"))
   
   If sDataNoteHeader.DocDate <> "" Then
      sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(left$(sDataNoteHeader.DocDate, 4)) + 543
   End If
   
   If gCurrBudgetEquipType = CONST_IN_BUDGET Then
      sDataNoteHeader.Subject = "ขออนุมัติแต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง (งานเงินทุนฯ)"
   ElseIf gCurrBudgetEquipType = CONST_OUT_BUDGET Then
      sDataNoteHeader.Subject = "ขออนุมัติแต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง (นอกเงินทุนฯ)"
   End If
   sDataCommitte.ComName1 = Trim$(SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME1"))
   sDataCommitte.ComName2 = Trim$(SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME2"))
   sDataCommitte.ComName3 = Trim$(SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME3"))
   sDataCommitte.CommitteTypeName = Trim$(SASDGetValue(gSaSc, lngSout, "DOC_NAME"))
   sDataCommitte.Inform = Trim$(SASDGetValue(gSaSc, lngSout, "INFORM"))
   sDataCommitte.result = Trim$(SASDGetValue(gSaSc, lngSout, "COMMITTEE_TYPE_NAME"))
   sDataCommitte.Find = Trim$(SASDGetValue(gSaSc, lngSout, "FIND"))
   sDataCommitte.Quantity = Trim$(SASDGetValue(gSaSc, lngSout, "QUANTITY"))
   sDataCommitte.DocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   sDataCommitte.SignName = Trim$(SASDGetValue(gSaSc, lngSout, "SIGN_NAME"))
   sDataCommitte.SignPos = Trim$(SASDGetValue(gSaSc, lngSout, "SIGN_POS"))

'   mskDate(CONST_EST_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_ESTABLISH_DATE"), , True)
     
     initCommitte = True
   
BEFORE_EXIT:
    Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
    Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "initCommitte")
   Err.Raise gErrhandler.LastErrNo, "initCommitte", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sCode As String

   If Not Validate_Data Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If

   If Not LoadData(CONST_SERVICE_OPT_GET_SHOW) Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   stbDetail.Selected(0) = True
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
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

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopupJN5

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

Private Sub mskDate_GotFocus(Index As Integer)
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
   On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   mskOrgCode.tag = ""
   txtOrgName.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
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

Private Sub stbDetail_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         Me.Frame3.Visible = False
         Me.Frame4.Visible = True
      Case 1
         Me.Frame3.Visible = True
         Me.Frame4.Visible = False
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      ClearScreen (True)
      GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      GoTo BEFORE_EXIT
   End If

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call ClearScreen(True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sServiceOption As String

   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   mJN5_DocNo = Trim$(txtDocNo.Text)

   If iMode = Add Then
      sServiceOption = CONST_SERVICE_OPT_GET_ADD
   Else
      iMode = Ready
      sServiceOption = CONST_SERVICE_OPT_GET_SHOW
   End If

   If Not LoadData(sServiceOption) Then GoTo BEFORE_EXIT
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True

   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg

   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub
