VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS859 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8700
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12795
   LinkTopic       =   "Form1"
   ScaleHeight     =   8700
   ScaleWidth      =   12795
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   30
      TabIndex        =   63
      Top             =   6735
      Width           =   11670
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   42
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   43
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   44
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8925
         TabIndex        =   47
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   45
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5850
         TabIndex        =   46
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10320
         TabIndex        =   64
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10320
         TabIndex        =   48
         Top             =   0
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   30
      TabIndex        =   0
      Top             =   -90
      Width           =   11670
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   7620
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   1
         Top             =   6360
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrCreateDate 
            Height          =   315
            Left            =   3690
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtUsrUpdateDate 
            Height          =   315
            Left            =   9405
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtUsrCreate 
            Height          =   315
            Left            =   810
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtUsrUpdate 
            Height          =   315
            Left            =   6435
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            TabIndex        =   9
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
            TabIndex        =   8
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
            TabIndex        =   7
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
            TabIndex        =   6
            Top             =   45
            Width           =   1140
         End
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   5850
         TabIndex        =   11
         Top             =   270
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
         Appearance      =   0  'Flat
         BackColor       =   &H00F6CB8E&
         ForeColor       =   &H80000008&
         Height          =   5265
         Left            =   30
         TabIndex        =   12
         Top             =   990
         Width           =   11595
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   5670
            Picture         =   "frmEMSS859.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   510
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   4500
            TabIndex        =   14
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
            TabIndex        =   15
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
         Begin EMS.SmartTextBox txtPosition_1 
            Height          =   315
            Left            =   4500
            TabIndex        =   16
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
         Begin EMS.SmartTextBox txtPosition_2 
            Height          =   315
            Left            =   4500
            TabIndex        =   18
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
            TabIndex        =   19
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
         Begin EMS.SmartTextBox txtPosition_3 
            Height          =   315
            Left            =   4500
            TabIndex        =   20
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
         Begin EMS.SmartTextBox TxtYear 
            Height          =   315
            Left            =   8190
            TabIndex        =   65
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
            TabIndex        =   66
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
            TabIndex        =   27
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
            TabIndex        =   26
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
            TabIndex        =   25
            Top             =   1290
            Width           =   645
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แต่งตั้งคณะกรรมการฯ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   2535
            TabIndex        =   24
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
            TabIndex        =   23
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
            TabIndex        =   22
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
            TabIndex        =   21
            Top             =   1650
            Width           =   1875
         End
      End
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         BackColor       =   &H00F6CB8E&
         ForeColor       =   &H80000008&
         Height          =   5265
         Left            =   30
         TabIndex        =   28
         Top             =   990
         Width           =   11595
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9690
            Picture         =   "frmEMSS859.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdAddress 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   3870
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   330
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Index           =   0
            Left            =   4290
            TabIndex        =   30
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
            Text            =   "สำนักเครื่องกล"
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Index           =   0
            Left            =   3150
            TabIndex        =   31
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
         Begin EMS.SmartTextBox txtTel 
            Height          =   315
            Left            =   8520
            TabIndex        =   32
            Top             =   330
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtDoc_No 
            Height          =   315
            Left            =   3150
            TabIndex        =   33
            Top             =   690
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   40
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtCOMMITTEE_TYPE_NAME 
            Height          =   315
            Left            =   3150
            TabIndex        =   35
            Top             =   1050
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtInform 
            Height          =   315
            Left            =   3150
            TabIndex        =   36
            Top             =   1410
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtFIND 
            Height          =   315
            Left            =   3150
            TabIndex        =   37
            Top             =   1770
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   3150
            TabIndex        =   38
            Top             =   2130
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999
            MaxLength       =   6
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtDOC_NAME 
            Height          =   315
            Left            =   5490
            TabIndex        =   39
            Top             =   2130
            Width           =   5325
            _ExtentX        =   9393
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Index           =   1
            Left            =   8520
            TabIndex        =   34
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
         Begin EMS.ComboSelect cboCommitte4 
            Height          =   315
            Left            =   8220
            TabIndex        =   40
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
         Begin EMS.SmartTextBox txtPosition_4 
            Height          =   315
            Left            =   8220
            TabIndex        =   41
            Top             =   3240
            Width           =   2585
            _ExtentX        =   4551
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึกข้อความ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6990
            TabIndex        =   60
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
            TabIndex        =   59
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
            TabIndex        =   58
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
            TabIndex        =   57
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
            TabIndex        =   56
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
            TabIndex        =   55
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
            TabIndex        =   54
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
            TabIndex        =   53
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
            TabIndex        =   52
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
            TabIndex        =   51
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
            TabIndex        =   50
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
            TabIndex        =   49
            Top             =   360
            Width           =   900
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   465
         Left            =   30
         TabIndex        =   61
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
      Begin VB.Label lblJN 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงถึงเลขที่ จน.5"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   4425
         TabIndex        =   62
         Top             =   315
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSS859"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS859"
Private Const SCREEN_ID = "EMSS859"
Private Const TITLE_NAME = "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
Private Const CONST_OPTION_UPDATE = "1"
Private Const CONST_OPTION_DELETE = "0"
Private Const CONST_IN_BUDGET = "F"
Private Const CONST_OUT_BUDGET = "B"
Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mScreenMode As TypeMode
Private mServiceName As String
Private mOBJECT_CODE As String
Private mFirstTime As Boolean
Private mJN5_ID As String
Public Property Let gOBJECT_CODE(pData As String)
   mOBJECT_CODE = pData
End Property

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True
   If txtDocNo.enabled Then txtDocNo.SetFocus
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

Private Sub cmdAddress_Click(Index As Integer)
   Call ShowPopUpOrg_Addresss(MskAddress.Item(Index), txtDescAdderss.Item(Index))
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

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnEdit As Boolean
   Dim sCode As String
   If mScreenMode.Mode = edit Then blnEdit = True Else blnEdit = False
   sCode = Trim$(txtDocNo.Text)
   If mScreenMode.Mode = Add Then
      Call bSetUI(mScreenMode.Mode)
   End If
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   If blnEdit Then
      If Not LoadData("E") Then
         GoTo BEFORE_EXIT
      End If
   End If
   mLock.UnlockUI
   stbDetail.Selected(0) = True
   If txtDocNo.enabled Then txtDocNo.SetFocus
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

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(mskDate.Item(Index))
   If mskDate.Item(Index).Text <> "__/__/____" Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      mskDate.Item(Index).SetFocus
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

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If MsgBox(GetMsg(Delete_Data_Confirm, "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB(CONST_OPTION_DELETE) Then GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   If Not LoadData("E") Then
      GoTo BEFORE_EXIT
   End If
   stbDetail.Selected(0) = True
   Call Check_cmd_Enabled(True)
   txtUsrCreate.Text = ""
   txtUsrCreateDate.Text = ""
   txtUsrUpdate.Text = ""
   txtUsrUpdateDate.Text = ""
   txtDocNo.Text = ""
   TxtYear.Text = ""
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = edit
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True
   If mskDate.Item(0).enabled Then mskDate.Item(0).SetFocus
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
   Unload frmEMSS859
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
   Dim loadFlag As Boolean
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim FrmPopUp As frmEMSS830
   Set FrmPopUp = New frmEMSS830
       FrmPopUp.gORG_ID = gUser.Org_ID
       FrmPopUp.gCase = gConstCaseJN5
       FrmPopUp.gService_Option = "JN5"
       
   Load FrmPopUp
   FrmPopUp.show vbModal
   loadFlag = FrmPopUp.gConfirm
   mJN5_ID = FrmPopUp.gJN5_ID
   txtDocNo.Text = FrmPopUp.gDOC_NO
   TxtYear.Text = FrmPopUp.gBUDGET_YEAR
   Unload FrmPopUp
   If loadFlag Then
      mFirstTime = True
      If LoadData("S") Then GoTo BEFORE_EXIT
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim sDataCommitte As clsCommitte
   Dim sDataNoteHeader As clsNoteHeader
   Dim mReport As ClsRptEMSF803
   Set mReport = New ClsRptEMSF803
   
   Set sDataCommitte = New clsCommitte
   Set sDataNoteHeader = New clsNoteHeader
   
   Call initCommitte(sDataCommitte, sDataNoteHeader, "S")
   
   mReport.C_FORM_NUMBER = "EMSS803"
   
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

Private Sub initCommitte(ByRef sDataCommitte As clsCommitte, ByRef sDataNoteHeader As clsNoteHeader, ByRef sCode As String)
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim blnEOF As Boolean
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   mServiceName = "E8_GetJN6Committee"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_INVALID_PRECONDITION Then
      Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " อ้างถึงเลขที่บันทึกข้อความ จน.1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_DATA_NOT_FOUND Then 'Check Case Add และ Edit
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sDataNoteHeader.OrgName = gUser.Org_Name
   sDataNoteHeader.OrgTel = gUser.Parent_Org_Tel
   sDataNoteHeader.DocNo = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "NOTE_DOC_NO"), 1, blnEOF))
   sDataNoteHeader.DocDate = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "NOTE_DOC_DATE"), 1, blnEOF))
   
   If sDataNoteHeader.DocDate <> "" Then
      sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(Left$(sDataNoteHeader.DocDate, 4)) + 543
   End If
   
   If gCurrBudgetEquipType = CONST_IN_BUDGET Then
      sDataNoteHeader.Subject = "ขออนุมัติแต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง (งานเงินทุนฯ)"
   ElseIf gCurrBudgetEquipType = CONST_OUT_BUDGET Then
      sDataNoteHeader.Subject = "ขออนุมัติแต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง (นอกเงินทุนฯ)"
   End If
   sDataCommitte.ComName1 = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME1"), 1, blnEOF))
   sDataCommitte.ComName2 = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME2"), 1, blnEOF))
   sDataCommitte.ComName3 = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME3"), 1, blnEOF))
   sDataCommitte.CommitteTypeName = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "DOC_NAME"), 1, blnEOF))
   sDataCommitte.Inform = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "COMMITTEE_TYPE_NAME"), 1, blnEOF))
   sDataCommitte.Result = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "INFORM"), 1, blnEOF))
   sDataCommitte.Find = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "FIND"), 1, blnEOF))
   sDataCommitte.Quantity = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "QUANTITY"), 1, blnEOF))
   sDataCommitte.DocNo = txtDocNo.Text
   sDataCommitte.SignName = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "SIGN_NAME"), 1, blnEOF))
   sDataCommitte.SignPos = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "SIGN_POS"), 1, blnEOF))
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub


Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   Dim sCode As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not Validate_Master Then GoTo BEFORE_EXIT
   If Not Update_ToDB(CONST_OPTION_UPDATE) Then GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   If Not LoadData("E") Then
      GoTo BEFORE_EXIT
   End If
   stbDetail.Selected(0) = True
   If txtDocNo.enabled Then txtDocNo.SetFocus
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

Private Function Delete_ToDB(ByVal sSerOption As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim s_JN1_ID As String
   Dim sData As String, sDataThai As String
   Delete_ToDB = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSerOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_ESTABLISH_DATE", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME1", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME2", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME3", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_POSITION1", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_POSITION2", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_POSITION3", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_DOC_NO", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_DOC_DATE", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INFORM", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMMITTEE_TYPE_NAME", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIND", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "QUANTITY", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NAME", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_NAME", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_POS", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   mServiceName = "E8_UpdJN6Committee"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Delete_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB(ByVal sSerOption As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim s_ESTABLISH_DATE As String
   Dim s_COMMITTEE_NAME1 As String
   Dim s_COMMITTEE_NAME2 As String
   Dim s_COMMITTEE_NAME3 As String
   Dim sPOSITION_1 As String
   Dim sPOSITION_2 As String
   Dim sPOSITION_3 As String
   Dim sDOC_NO As String
   Dim sDoc_Date As String
   Dim sInform As String
   Dim sCOMMITTEE_TYPE_NAME As String
   Dim sFind As String
   Dim sQuantity As String
   Dim sDOC_NAME As String
   Dim sSIGN_NAME As String
   Dim sSIGN_POS As String
   Dim sMsgThai As String
   Dim sData As String
   Update_ToDB = False
   s_ESTABLISH_DATE = DateDMY2YMD(Trim$(mskDate.Item(0).Text))
   s_COMMITTEE_NAME1 = Trim$(cboCommitte1.Text)
   s_COMMITTEE_NAME2 = Trim$(cboCommitte2.Text)
   s_COMMITTEE_NAME3 = Trim$(cboCommitte3.Text)
   sPOSITION_1 = Trim$(txtPosition_1.Text)
   sPOSITION_2 = Trim$(txtPosition_2.Text)
   sPOSITION_3 = Trim$(txtPosition_3.Text)
   
   'KACHANBADIN EDIT 05/11/2553 : เพิ่ม รับข้อมูล
   sDOC_NO = Trim$(txtDoc_No.Text)
   sDoc_Date = Trim$(mskDate.Item(1).Text)
   If sDoc_Date <> "__/__/____" Then
      sDoc_Date = DateDMY2YMD(Trim$(mskDate.Item(1).Text))
   Else
      sDoc_Date = ""
   End If
   sInform = Trim$(txtInform.Text)
   sCOMMITTEE_TYPE_NAME = Trim$(txtCOMMITTEE_TYPE_NAME.Text)
   sFind = Trim$(txtFIND.Text)
   sQuantity = Replace(Trim$((txtQUANTITY.Text)), ",", "")
   sDOC_NAME = Trim$(txtDOC_NAME.Text)
   sSIGN_NAME = Trim$(cboCommitte4.Text)
   sSIGN_POS = Trim$(txtPosition_4.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSerOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_ESTABLISH_DATE", s_ESTABLISH_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME1", s_COMMITTEE_NAME1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME2", s_COMMITTEE_NAME2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME3", s_COMMITTEE_NAME3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_POSITION1", sPOSITION_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_POSITION2", sPOSITION_2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN6_POSITION3", sPOSITION_3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If sDoc_Date <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "NOTE_DOC_DATE", sDoc_Date) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "INFORM", sInform) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMMITTEE_TYPE_NAME", sCOMMITTEE_TYPE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIND", sFind) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "QUANTITY", sQuantity) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NAME", sDOC_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_NAME", sSIGN_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_POS", sSIGN_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   mServiceName = "E8_UpdJN6Committee"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Update_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   Dim loadFlag As Boolean
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim FrmPopUp As frmEMSS830
   Set FrmPopUp = New frmEMSS830
       FrmPopUp.gORG_ID = gUser.Org_ID
       FrmPopUp.gCase = gConstCaseJN5
       FrmPopUp.gService_Option = "JN5"
       
   Load FrmPopUp
   FrmPopUp.show vbModal
   loadFlag = FrmPopUp.gConfirm
   mJN5_ID = FrmPopUp.gJN5_ID
   txtDocNo.Text = FrmPopUp.gDOC_NO
   TxtYear.Text = FrmPopUp.gBUDGET_YEAR
   Unload FrmPopUp
   If loadFlag Then
      mFirstTime = True
      If LoadData("S") Then GoTo BEFORE_EXIT
   End If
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
   Call Refresh_Tab_Control(Me)
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call HideMainMenu(True)
   MskAddress(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtDescAdderss(0).Text = gUser.Org_FullName
   txtTel.Text = gUser.Parent_Org_Tel
   txtTel.enabled = False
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
   Set frmEMSS859 = Nothing
   Call ShowMainMenu(True)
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
  
   mScreenMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      lblJN.Caption = "อ้างอิงถึงเลขที่ จน.5 "
   End If
'   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
'      lblJN.Caption = "อ้างถึงเลขที่บัญชีพัสดุที่ควรจำหน่าย "
'   End If
   
   Call setTab
   Call bSetUI(mScreenMode.Mode)
   Me.Frame3.Visible = False
   Me.Frame4.Visible = True
   stbDetail.ShowMenu
   stbDetail.Selected(0) = True
   mFirstTime = True
   cboCommitte1.Clone = gCboOfficer
   cboCommitte2.Clone = gCboOfficer
   cboCommitte3.Clone = gCboOfficer
   cboCommitte4.Clone = gCboOfficer
   
   cboCommitte1.LockLevel = cbsOffice
   cboCommitte2.LockLevel = cbsOffice
   cboCommitte3.LockLevel = cbsOffice
   cboCommitte4.LockLevel = cbsOffice
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame4.BackColor = COLOR_TAB_PANEL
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

Private Sub setTab()
   stbDetail.AddMenu ("คณะกรรมการ")
   stbDetail.AddMenu ("รายละเอียดบันทึกข้อความ")
   stbDetail.ShowMenu
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdPrint.tag = gE8_CMD_PRINT
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind(0).tag = gE8_CMD_SERACH
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo()
   On Error GoTo ErrHandle
   Dim sDOC_NO As String
   Dim errcode As Long
   Dim FrmPopUp As frmEMSS820
   Set FrmPopUp = New frmEMSS820
   FrmPopUp.gCase = gConstCaseJN1
   FrmPopUp.gService_Type = "JN1"
   Load FrmPopUp
   FrmPopUp.show vbModal
   If FrmPopUp.gConfirm Then
      sDOC_NO = FrmPopUp.gDocNo1
      Unload FrmPopUp
      txtDocNo.Text = sDOC_NO
      Me.MousePointer = 11
      Screen.MousePointer = 11
      If Not LoadData("E") Then GoTo BEFORE_EXIT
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

Private Function LoadData(ByVal sCode As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData(25) As String
   Dim s_FLAG_YEARLY As String
   Dim blnEOF As Boolean
   LoadData = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   mServiceName = "E8_GetJN6Committee"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_INVALID_PRECONDITION Then
      Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " อ้างถึงเลขที่บันทึกข้อความ จน.1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_DATA_NOT_FOUND Then 'Check Case Add และ Edit
      If mScreenMode.Mode <> Add Then
         Call GetResMsg(0, GetMsg(No_Data_Found, "คณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         Call Check_cmd_Enabled(True)
         LoadData = False
      Else
         txtDOC_NAME.Text = "บัญชีวัสดุเครื่องจักรกล ที่ควรจำหน่าย จน.5"
         LoadData = True
      End If
      
      If mScreenMode.Mode <> Add And mScreenMode.Mode <> edit Then
         txtDocNo.Text = ""
         TxtYear.Text = ""
      End If
      
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

'SECTION GET DATA FROM DB
   pData(0) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN5_ID"), 1, blnEOF))
   pData(1) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_DOC_DATE"), 1, blnEOF))
   pData(2) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_ESTABLISH_DATE"), 1, blnEOF))
   pData(24) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "BUDGET_YEAR"), 1, blnEOF))
   TxtYear.Text = pData(24)
   mJN5_ID = pData(0)
   
   If mScreenMode.Mode <> Add Then
      If mScreenMode.Mode = Initial And pData(2) = "" And mFirstTime Then
            Call GetResMsg(0, GetMsg(No_Data_Found, "คณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Call Check_cmd_Enabled(True)
            If mScreenMode.Mode <> Add And mScreenMode.Mode <> edit Then
               txtDocNo.Text = ""
               TxtYear.Text = ""
            End If
      ElseIf mScreenMode.Mode = Initial And pData(2) = "" Then
            Call Check_cmd_Enabled(True)
            mskDate(0).Text = gConstMskDate
            mskDate(1).Text = gConstMskDate
      Else
            pData(3) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME1"), 1, blnEOF))
            pData(4) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_POSITION1"), 1, blnEOF))
            pData(5) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME2"), 1, blnEOF))
            pData(6) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_POSITION2"), 1, blnEOF))
            pData(7) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME3"), 1, blnEOF))
            pData(8) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_POSITION3"), 1, blnEOF))
            pData(9) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_CREATE_USER"), 1, blnEOF))
            pData(10) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"), 1, blnEOF))
            pData(11) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_UPDATE_USER"), 1, blnEOF))
            pData(12) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"), 1, blnEOF))
            pData(13) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "FLAG_APPROVE"), 1, blnEOF))
            pData(14) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "NOTE_DOC_NO"), 1, blnEOF))
            pData(15) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "NOTE_DOC_DATE"), 1, blnEOF))
            pData(16) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "INFORM"), 1, blnEOF))
            pData(17) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "COMMITTEE_TYPE_NAME"), 1, blnEOF))
            pData(18) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "FIND"), 1, blnEOF))
            
            If mScreenMode.Mode = Add Then
               pData(19) = SASDGetValue(gSaSc, rcode, "COUNT_PART")
            Else
               pData(19) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "QUANTITY"), 1, blnEOF))
            End If
   
            pData(20) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "DOC_NAME"), 1, blnEOF))
            pData(21) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "SIGN_NAME"), 1, blnEOF))
            pData(22) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "SIGN_POS"), 1, blnEOF))
            pData(23) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "DOC_NO"), 1, blnEOF))
            
         'SECTION PUT DATA TO CONTROL
            
            cboCommitte1.Text = pData(3)
            cboCommitte2.Text = pData(5)
            cboCommitte3.Text = pData(7)
            txtUsrCreate.Text = pData(9)
            txtUsrCreateDate.Text = ThaiDate(pData(10))
            txtUsrUpdate.Text = pData(11)
            txtUsrUpdateDate.Text = ThaiDate(pData(12))
            txtPosition_1.Text = pData(4)
            txtPosition_2.Text = pData(6)
            txtPosition_3.Text = pData(8)
            txtDoc_No.Text = pData(14)
            
            If pData(2) <> "" Then
               mskDate.Item(0).Text = ThaiDate(pData(2), True)
            Else
               mskDate.Item(0).Text = gConstMskDate
            End If
            If pData(15) <> "" Then
               mskDate.Item(1).Text = ThaiDate(pData(15), True)
            Else
               mskDate.Item(1).Text = gConstMskDate
            End If
            txtCOMMITTEE_TYPE_NAME.Text = pData(17)
            txtInform.Text = pData(16)
            txtFIND.Text = pData(18)
            
            txtQUANTITY.Text = Format_Number(pData(19), 0, True)
            txtDOC_NAME.Text = pData(20)
            cboCommitte4.Text = pData(21)
            txtPosition_4.Text = pData(22)
            txtDocNo.Text = pData(23)
            Call Check_cmd_Enabled(False)
      End If
   Else
      If mScreenMode.Mode = Add And pData(2) <> "" Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "อ้างอิงถึงเลขที่ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
      End If
      s_FLAG_YEARLY = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "FLAG_YEARLY"), 1, blnEOF))
      If s_FLAG_YEARLY = "N" Then
         txtInform.Text = "ตรวจสอบวัสดุเครื่องจักรกลระหว่างปี"
      ElseIf s_FLAG_YEARLY = "Y" Then
         txtInform.Text = "ตรวจสอบวัสดุเครื่องจักรกลประจำปี"
      End If
      txtDOC_NAME.Text = "บัญชีพัสดุที่ควรจำหน่าย จน.5"
      txtQUANTITY.Text = Format_Number(SASDGetValue(gSaSc, rcode, "COUNT_PART"), 0, True)
   End If
   mFirstTime = False
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearData()
   On Error GoTo ErrHandle
   Dim UI  As control
   For Each UI In Controls
      If TypeOf UI Is SmartTextBox Then
         If UI.Name <> "txtDocNo" Then
            UI.Text = ""
            UI.tag = ""
         End If
      ElseIf TypeOf UI Is MaskEdBox Then
         If UI.Name = "mskDate" Then
            UI.Text = "__/__/____"
         End If
         If UI.Name = "MskAddress" Then
            UI.Text = "___-__"
         End If
      ElseIf TypeOf UI Is ComboSelect Then
         UI.Text = ""
      End If
   Next
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub Check_cmd_Enabled(ByVal blnNoData As Boolean)
   On Error GoTo ErrHandle
   If blnNoData Then
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)  '    True
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      cmdSearch.enabled = cBoolTag(cmdSearch.tag)     ' True
      cmdAdd.Visible = True
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdSearch.Visible = True
      cmdPrint.Visible = False
      cmdPrint.enabled = False
   Else
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
      cmdEdit.enabled = cBoolTag(cmdEdit.tag)  '  True
      cmdDelete.enabled = cBoolTag(cmdDelete.tag) '   True
      cmdSearch.enabled = cBoolTag(cmdSearch.tag)    ' True
      cmdAdd.Visible = True
      cmdEdit.Visible = True
      cmdDelete.Visible = True
      cmdSearch.Visible = True
      cmdPrint.Visible = True
      cmdPrint.enabled = cBoolTag(cmdPrint.tag)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_cmd_Enabled")
   Err.Raise gErrhandler.LastErrNo, "Check_cmd_Enabled", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Dim sCode As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData(3) As String
   Dim blnEOF As Boolean
      Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   Validate_Master = False
'   If mScreenMode.Mode = Add Then
'      If Trim$(txtDocNo.Text) = "" Then
'         Call GetResMsg(0, GetMsg(Missing_Data, "อ้างถึงเลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         stbDetail.Selected(0) = True
'         If txtDocNo.enabled Then txtDocNo.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If mScreenMode.Mode = Add Then
      If Trim$(txtDocNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "อ้างถึงเลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         If txtDocNo.enabled Then txtDocNo.SetFocus
         GoTo BEFORE_EXIT
'      Else
'         sCode = Trim$(txtDocNo.Text)
'         If Not LoadData("E") Then
'            mLock.UnlockUI
'            stbDetail.Selected(0) = True
'            If txtDocNo.enabled Then txtDocNo.SetFocus
'         End If
'         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate.Item(0).Text = "__/__/____" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่แต่งตั้งคณะกรรมการฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      mskDate.Item(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date(mskDate.Item(0).Text, True, , "วันที่แต่งตั้งคณะกรรมการฯ", , False) Then
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         mskDate.Item(0).SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not Validate_Date_InBudgetYear(mskDate.Item(0), TxtYear.Text) Then
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         mskDate.Item(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
'      mskDate(1).Text = mskDate(0).Text
   End If
   If Trim$(cboCommitte1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      cboCommitte1.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPosition_1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      txtPosition_1.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommitte2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      cboCommitte2.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPosition_2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      txtPosition_2.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommitte3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      cboCommitte3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommitte1.Text) = Trim$(cboCommitte2.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการสอบหาข้อเท็จจริงซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      cboCommitte2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommitte1.Text) = Trim$(cboCommitte3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการสอบหาข้อเท็จจริงซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      cboCommitte3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommitte2.Text) = Trim$(cboCommitte3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการสอบหาข้อเท็จจริงซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      cboCommitte2.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPosition_3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      txtPosition_3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
    If val(Trim(txtQUANTITY.Text)) < 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " จำนวนต้องมีค่ามากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      txtQUANTITY.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate.Item(1).Text, False, , Label2.Caption, , False) Then
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      GoTo BEFORE_EXIT
'   ElseIf Not Validate_Date_InBudgetYear(mskDate.Item(1), TxtYear.Text) Then
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      GoTo BEFORE_EXIT
   End If
   
   
   Call cls.AddCombo(cboCommitte1)
   Call cls.AddCombo(cboCommitte2)
   Call cls.AddCombo(cboCommitte3)
   Call cls.AddCombo(cboCommitte4)
   If Not cls.Validate Then
      Validate_Master = False
      GoTo BEFORE_EXIT
   End If
   
   If mScreenMode.Mode = Add Then
      pSASD = gSaSc.SASDAlloc
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      
      mServiceName = "E8_GetJN6Committee"
      If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
      If rcode <= 0 Then
         Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
         Call EndProgram
         GoTo BEFORE_EXIT
      End If
      sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
      If val(sData) = RET_INVALID_PRECONDITION Then
         Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " อ้างอิงถึงเลขที่ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
         sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
         Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
      End If
   
   'SECTION GET DATA FROM DB
      pData(0) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN5_ID"), 1, blnEOF))
      pData(1) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "BUDGET_YEAR"), 1, blnEOF))
      pData(2) = Trim$(GetParam(SASDGetValue(gSaSc, rcode, "JN6_ESTABLISH_DATE"), 1, blnEOF))
      mJN5_ID = pData(0)
      TxtYear.Text = pData(1)
         If mScreenMode.Mode = Add And pData(2) <> "" Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, "อ้างอิงถึงเลขที่ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
             GoTo BEFORE_EXIT
         End If
   End If
   
   Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   Dim UI As control
   Dim sBlank As String
   sBlank = ""
   stbDetail.Selected(0) = True
      Select Case enScrMode
         Case Enum_ScrMode.Initial
            cmdAdd.enabled = False
            cmdEdit.enabled = False
            cmdDelete.enabled = False
            cmdSave.enabled = False
            cmdCancel.enabled = False
            cmdAdd.Visible = True
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = True
            cmdSave.Visible = False
            cmdCancel.Visible = False
            cmdExit.Visible = True
            cmdPrint.Visible = False
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                  If UI.Name = "txtDocNo" Then
                     UI.Locked = False
                     UI.TabStop = True
                    ' UI.Text = ""
                     UI.tag = ""
                  Else
                     UI.Locked = True
                     UI.TabStop = False
                   '  UI.Text = ""
                     UI.tag = ""
                  End If
                  If UI.Name = "txtDocNo" Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = False
                  If UI.Name = "mskDate" Then
                     'UI.Text = "__/__/____"
                  End If
                  If UI.Name = "MskAddress" Then
                    ' UI.Text = "___-__"
                  End If
               ElseIf TypeOf UI Is ComboBox Then
                  UI.Locked = True
                  UI.enabled = False
               '  UI.Text = ""
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.Name = "cmdDelete" Or UI.Name = "cmdEdit" Then
                     UI.enabled = False
                  ElseIf UI.Name = "cmdExit" Then
                     UI.enabled = True
                  ElseIf UI.Name = "cmdSearch" Or UI.Name = "cmdAdd" Then
                     UI.enabled = cBoolTag(UI.tag)     '  True
                  ElseIf UI.Name = "cmdFind" Then
                     If UI.Index = 0 Then
                        UI.enabled = cBoolTag(UI.tag)  ' True
                     Else
                        UI.enabled = False
                     End If
                  Else
                     UI.enabled = False
                  End If
                  'PENG 26/11/2553 CBOSELECT COMMITTEE
               ElseIf TypeOf UI Is ComboSelect Then
                     UI.enabled = False
                     UI.Text = sBlank
               End If
            Next
         Case Enum_ScrMode.Add
            cmdAdd.enabled = False
            cmdCancel.enabled = True
            cmdExit.enabled = False
            cmdSave.enabled = True
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdSave.Visible = True
            cmdCancel.Visible = True
            cmdExit.Visible = False
            For Each UI In Controls
            
               If TypeOf UI Is SmartTextBox Then
                  If UI.Name = "txtDescAdderss" Then
                     UI.enabled = False
                     UI.TabStop = False
                  ElseIf UI.Name = "txtUsrCreate" Or UI.Name = "txtUsrCreateDate" Or _
                     UI.Name = "txtUsrUpdate" Or UI.Name = "txtUsrUpdateDate" Then
                     UI.Locked = True
                     UI.TabStop = False
                     UI.tag = ""
                  Else
                     UI.Locked = False
                     UI.TabStop = True
                     UI.Text = ""
                     UI.tag = ""
                     mJN5_ID = ""
                  End If
                  If UI.Name = "txtDocNo" Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  If UI.Name = "mskDate" Then
                     UI.Text = "__/__/____"
                  End If
                  If UI.Name = "MskAddress" Then
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is ComboBox Then
                  UI.Locked = False
                  UI.enabled = True
                  UI.Text = ""
                  
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.Name = "cmdDate" Then
                     UI.enabled = True
                  ElseIf UI.Name = "cmdAddress" Then
                     UI.enabled = False
                  ElseIf UI.Name = "cmdFind" Then
                     If UI.Index = 0 Then
                        UI.enabled = cBoolTag(UI.tag)  'True
                     Else
                        UI.enabled = False
                     End If
                  End If
               ElseIf TypeOf UI Is ComboSelect Then
                     UI.enabled = True
                     UI.Text = sBlank
               End If
            Next
         Case Enum_ScrMode.edit
            cmdAdd.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdSave.Visible = True
            cmdCancel.Visible = True
            cmdExit.Visible = False
            cmdEdit.enabled = False
            cmdSave.enabled = True
            cmdCancel.enabled = True
            cmdExit.enabled = False
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                  If UI.Name = "txtDocNo" Then
                      UI.Locked = True
                     UI.TabStop = False
                  ElseIf UI.Name = "TxtYear" Or UI.Name = "txtDocNo" Or _
                     UI.Name = "txtUsrCreate" Or UI.Name = "txtUsrCreateDate" Or _
                     UI.Name = "txtUsrUpdate" Or UI.Name = "txtUsrUpdateDate" Then
                     UI.Locked = True
                     UI.TabStop = False
                  Else
                     UI.Locked = False
                     UI.TabStop = True
                  End If
                  If UI.Name = "txtDocNo" Then
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  If UI.Name = "MskAddress" Then
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is ComboBox Then
                  UI.Locked = False
                  UI.enabled = True
               ElseIf TypeOf UI Is ComboSelect Then
                     UI.enabled = True
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.Name = "cmdDate" Then
                     UI.enabled = True
                  ElseIf UI.Name = "cmdAddress" Then
                     UI.enabled = False
                  ElseIf UI.Name = "cmdFind" Then
                     If UI.Index = 0 Then
                        UI.enabled = False
                     Else
                        UI.enabled = False
                     End If
                  End If
               End If
            Next
      End Select
'      mskDate(1).enabled = False
      MskAddress(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtDescAdderss(0).Text = gUser.Org_FullName
      txtTel.Text = gUser.Parent_Org_Tel
      txtTel.enabled = False
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

'Private Sub mskDate_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightMaskEdBox(mskDate)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub mskDate_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
''If KeyCode = vbKeyReturn Then
''   SendKeys "{TAB}"
''End If
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtCommitte1_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(txtCommitte1)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtCommitte1_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtCommitte2_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(txtCommitte2)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtCommitte2_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtCommitte3_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(txtCommitte3)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtCommitte3_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub stbDetail_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mskDate.Item(0).Text <> "__/__/____" And Index = 1 Then
      If Not Validate_Date(mskDate.Item(0).Text, True, , "วันที่แต่งตั้งคณะกรรมการฯ", , False) Then
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         mskDate.Item(0).SetFocus
         GoTo BEFORE_EXIT
      End If
'      mskDate(1).Text = mskDate(0).Text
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
   If mScreenMode.Mode <> Add Then
      Call ClearData
      Call Check_cmd_Enabled(True)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDocNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
   Dim sCode As String
   If KeyCode = vbKeyReturn Then
      If mScreenMode.Mode = Initial Or mScreenMode.Mode = Add Then
         If Trim$(txtDocNo.Text) = "" Then
            'SendKeys "{TAB}"
         Else
         
            If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
               Call ShowMsgbox_NoPermission(TITLE_NAME)
               GoTo BEFORE_EXIT
            End If
            sCode = Trim$(txtDocNo.Text)
            mFirstTime = True
            If Not LoadData("E") Then
               If mScreenMode.Mode <> Add Then Call ClearData
               GoTo BEFORE_EXIT
            End If
            'If mScreenMode.Mode = Add Then SendKeys "{TAB}"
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_1_GotFocus()
   On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPosition_1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_2_GotFocus()
   On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPosition_2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_3_GotFocus()
   On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPosition_3)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommitte1_Change()
   txtPosition_1.Text = cboCommitte1.Text2
End Sub

Private Sub cboCommitte1_Click()
   txtPosition_1.Text = cboCommitte1.Text2
End Sub

Private Sub cboCommitte2_Change()
   txtPosition_2.Text = cboCommitte2.Text2
End Sub

Private Sub cboCommitte2_Click()
   txtPosition_2.Text = cboCommitte2.Text2
End Sub

Private Sub cboCommitte3_Change()
   txtPosition_3.Text = cboCommitte3.Text2
End Sub

Private Sub cboCommitte3_Click()
   txtPosition_3.Text = cboCommitte3.Text2
End Sub

Private Sub cboCommitte4_Change()
   txtPosition_4.Text = cboCommitte4.Text2
End Sub

Private Sub cboCommitte4_Click()
   txtPosition_4.Text = cboCommitte4.Text2
End Sub

