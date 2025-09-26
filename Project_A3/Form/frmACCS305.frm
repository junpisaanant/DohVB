VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS305 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetailAccount 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   6750
      TabIndex        =   53
      Top             =   6660
      Width           =   1905
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5400
      TabIndex        =   33
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9060
      TabIndex        =   32
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4050
      TabIndex        =   31
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   30
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   29
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   28
      Top             =   6660
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   0
      TabIndex        =   18
      Top             =   -30
      Width           =   11715
      Begin MSMask.MaskEdBox mskBorrowNo 
         Height          =   315
         Left            =   3630
         TabIndex        =   6
         Top             =   1740
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboReceiveName 
         Height          =   315
         Left            =   3630
         TabIndex        =   16
         Top             =   4680
         Width           =   4575
         _ExtentX        =   8070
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   4320
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   840
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   8130
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1305
         Width           =   375
      End
      Begin VB.CommandButton cmdBorrow 
         Caption         =   "..."
         Height          =   315
         Left            =   5490
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1740
         Width           =   375
      End
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   19
         Top             =   6060
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   3300
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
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
            Left            =   6240
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   9300
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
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
            Left            =   60
            TabIndex        =   27
            Top             =   135
            Width           =   435
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2640
            TabIndex        =   26
            Top             =   135
            Width           =   645
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8340
            TabIndex        =   25
            Top             =   135
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5520
            TabIndex        =   24
            Top             =   135
            Width           =   675
         End
      End
      Begin EMS.SmartTextBox txtRvNo 
         Height          =   315
         Left            =   3630
         TabIndex        =   3
         Top             =   1305
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
         Index           =   0
         Left            =   6990
         TabIndex        =   4
         Top             =   1305
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   4725
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   840
         Width           =   3765
         _ExtentX        =   6641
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   3630
         TabIndex        =   0
         Top             =   840
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBorrowName 
         Height          =   315
         Left            =   3630
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   2175
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtBorrowPos 
         Height          =   315
         Left            =   3630
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   2640
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtRvAmt 
         Height          =   315
         Left            =   7050
         TabIndex        =   15
         Top             =   4230
         Width           =   1455
         _ExtentX        =   2566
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
      Begin EMS.SmartTextBox txtBorrowDesc 
         Height          =   495
         Left            =   3630
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   3105
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MultiLine       =   -1  'True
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
      Begin EMS.SmartTextBox txtApproveAmt 
         Height          =   315
         Left            =   7050
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   3750
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtDueDate 
         Height          =   315
         Left            =   3630
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   4230
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtBorrowDate 
         Height          =   315
         Left            =   6990
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtBorrowAmt 
         Height          =   315
         Left            =   3630
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   3750
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtReceivePostion 
         Height          =   315
         Left            =   3630
         TabIndex        =   51
         Top             =   5130
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin VB.Label lblReceivePostion 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2925
         TabIndex        =   52
         Top             =   5190
         Width           =   645
      End
      Begin VB.Label lblReceiveName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้รับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3045
         TabIndex        =   50
         Top             =   4740
         Width           =   495
      End
      Begin VB.Label lblTotalRvAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงินยืม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2550
         TabIndex        =   49
         Top             =   3810
         Width           =   975
      End
      Begin VB.Label lblBaht 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   5190
         TabIndex        =   48
         Top             =   3810
         Width           =   285
      End
      Begin VB.Label lblBaht 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   8640
         TabIndex        =   47
         Top             =   3810
         Width           =   285
      End
      Begin VB.Label lblDueDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กำหนดส่งคืน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2655
         TabIndex        =   46
         Top             =   4290
         Width           =   900
      End
      Begin VB.Label lblAprroveAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงินที่อนุมัติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5355
         TabIndex        =   45
         Top             =   3810
         Width           =   1620
      End
      Begin VB.Label lblBorrowDesc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดค่าใช้จ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2070
         TabIndex        =   44
         Top             =   3105
         Width           =   1455
      End
      Begin VB.Label lblRvAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงินตามใบสำคัญ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5325
         TabIndex        =   42
         Top             =   4290
         Width           =   1650
      End
      Begin VB.Label lblBaht 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   8640
         TabIndex        =   41
         Top             =   4290
         Width           =   285
      End
      Begin VB.Label lblBorrowPos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2925
         TabIndex        =   40
         Top             =   2700
         Width           =   600
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2835
         TabIndex        =   39
         Top             =   900
         Width           =   690
      End
      Begin VB.Label lblRvNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบรับใบสำคัญ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2175
         TabIndex        =   38
         Top             =   1365
         Width           =   1350
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   6630
         TabIndex        =   37
         Top             =   1365
         Width           =   315
      End
      Begin VB.Label lblBorrowName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ได้รับใบสำคัญจาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2265
         TabIndex        =   36
         Top             =   2235
         Width           =   1260
      End
      Begin VB.Label lblBorrowNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เพื่อส่งใช้เงินยืมตามสัญญาเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1320
         TabIndex        =   35
         Top             =   1800
         Width           =   2205
      End
      Begin VB.Label lblBorrowDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6465
         TabIndex        =   34
         Top             =   1800
         Width           =   480
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10415
      TabIndex        =   17
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10415
      TabIndex        =   43
      Top             =   6660
      Width           =   1300
   End
End
Attribute VB_Name = "frmACCS305"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS305"
Private Const SCREEN_ID = "ACCS305"
Private Const TITLE_NAME = "จัดทำใบรับใบสำคัญเงินรองจ่าย"
Private rpt As clsReport
Private mErrCode As Long

Private Enum GCOL_JR
   C_JR_JOURNAL_DESC
   C_JR_EF_TYPE
   C_JR_BUDGET_YEAR
   C_JR_ACC_ID
   C_JR_JR_FLAG
   C_JR_JR_AMT
   C_JR_COUNT
End Enum

Private Const CA_RV_DATE = 0

Private Const COMPLETE_FLAG_Y = "Y"
Private Const COMPLETE_FLAG_N = "N"
Private Const SVO_FOR_RV As String = "1"

Private mCArrayJournal As CgrdArray
Private mClsJournal As clsAccJournal
Private mMainMode As Enum_ScrMode

Private mRvID As String
Private mBorrowID As String
Private mFromACCS304 As Boolean
Private mBorrowNo As String
Private mTmpRvAmt As String
Private mTmpTotalRvAmt As String
Private mCompleteFlag As String
Private mJournalBudgetYear As String
Private mInitBorrowNo As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_FROM_ACCS304(value As Boolean)
   mFromACCS304 = value
End Property

Public Property Let P_BORROW_NO(value As String)
   mBorrowNo = value
End Property


Private Sub cboReceiveName_Change()
On Error GoTo ErrHandle
   
   txtReceivePostion.Text = cboReceiveName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReceiveName_Click()
On Error GoTo ErrHandle
   
   txtReceivePostion.Text = cboReceiveName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A301"
         frm2.P_DOC_ID = mRvID
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   Call mLock.Init(Me)
   
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Call ClearData
   
   mMainMode = Add
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   
   mMainMode = edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบรับใบสำคัญเงินรองจ่าย"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteRV Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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
   
   Dim frmSearch As frmACCS305s
   
   Set frmSearch = New frmACCS305s
   frmSearch.Show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   mRvID = frmSearch.P_RV_ID
   
   If Not GetRV Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Set frmSearch = Nothing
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
  
  
   Set rpt = New clsRptACCF303
   Call rpt.AddParam(mskOrgCode.tag, "ORG_ID")
   Call rpt.AddParam(txtOrgName.Text, "ORG_NAME")
   Call rpt.AddParam(mRvID, "RV_ID")
   Call rpt.AddParam("", "PRINT_COPY_ONLY")
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP


'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
'############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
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
   
   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LookUpAccJournal Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mMainMode
      Case Add
         If Not InsertRV Then
            GoTo BEFORE_EXIT
         End If
         
      Case edit
      If Not UpdateRV Then
         GoTo BEFORE_EXIT
      End If
         
   End Select
   
   If Not GetRV Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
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
   
   Select Case mMainMode
      Case Add
         Call ClearData
         mMainMode = Initial
         
      Case edit
         Call ClearData
         If Not GetRV Then
            GoTo BEFORE_EXIT
         End If
         mMainMode = Ready
         
   End Select
   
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
   
   If mFromACCS304 Then
      mLock.LockUI
      frmACCS304.RefreshData
      mLock.UnlockUI
   End If
   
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBorrow_Click()
On Error GoTo ErrHandle
   
   Dim frmBorrow As frmACCS304s
   
   Set frmBorrow = New frmACCS304s
   frmBorrow.P_LOCK_ORG = True
   frmBorrow.P_FLAG_FROM_RV = True
   frmBorrow.P_COMPLETE_FLAG = False
   frmBorrow.Show vbModal
   
   If Not frmBorrow.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   mskBorrowNo.Text = frmBorrow.P_DOC_NO
   mBorrowID = frmBorrow.P_BORROW_ID
   txtBorrowDate.Text = frmBorrow.P_DOC_DATE
   txtBorrowName.Text = frmBorrow.P_BORROW_NAME
   txtBorrowPos.Text = frmBorrow.P_BORROW_POS
   txtBorrowDesc.Text = frmBorrow.P_BORROW_DESC
   txtApproveAmt.Text = frmBorrow.P_APPROVE_AMT
   txtDueDate.Text = frmBorrow.P_DUE_DATE
   txtBorrowAmt.Text = frmBorrow.P_BORROW_AMT

BEFORE_EXIT:
   Set frmBorrow = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBorrow_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskBorrowNo_Change()
On Error GoTo ErrHandle
   
   Call ClearBorrow
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBorrowNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBorrowNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskBorrowNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBorrowNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBorrowNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mskBorrowNo.Text = mInitBorrowNo Then
      MsgBox GetMsg(Missing_Data, "เลขที่สัญญาเงินยืมทดรองจ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskBorrowNo.Enabled Then
         mskBorrowNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ListBorrow Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskBorrowNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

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

Private Sub txtBorrowName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBorrowName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowPos_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBorrowPos)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowPos_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrgName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRvAmt_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRvAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRvAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRvNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRvNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRvNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtRvNo.maxLength = 20
   
   txtRvAmt.InputStyle = eCurrency
   
   txtRvAmt.MaxValue = 9999999999999.99
   
   txtApproveAmt.alignment = vbRightJustify
   txtBorrowAmt.alignment = vbRightJustify
   txtRvAmt.alignment = vbRightJustify
   
   cboReceiveName.Clone = gCboOfficer
   cboReceiveName.LockLevel = cbsOffice
   
   txtReceivePostion.maxLength = 100

   mInitBorrowNo = "บย." & gUser.Org_Code & "/____/___"
   mskBorrowNo.Text = mInitBorrowNo
   mskBorrowNo.Mask = "บย." & gUser.Org_Code & "/####/###"

   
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
   mskOrgCode.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtRvNo.TabIndex = Index
   Index = Index + 1
   mskDate(CA_RV_DATE).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_RV_DATE).TabIndex = Index
   Index = Index + 1
   txtBorrowName.TabIndex = Index
   Index = Index + 1
   txtBorrowPos.TabIndex = Index
   Index = Index + 1
   mskBorrowNo.TabIndex = Index
   Index = Index + 1
   cmdBorrow.TabIndex = Index
   Index = Index + 1
   txtBorrowDate.TabIndex = Index
   Index = Index + 1
   txtBorrowName.TabIndex = Index
   Index = Index + 1
   txtBorrowPos.TabIndex = Index
   Index = Index + 1
   txtBorrowDesc.TabIndex = Index
   Index = Index + 1
   txtApproveAmt.TabIndex = Index
   Index = Index + 1
   txtDueDate.TabIndex = Index
   Index = Index + 1
   txtRvAmt.TabIndex = Index
   Index = Index + 1
   cboReceiveName.TabIndex = Index
   Index = Index + 1
   txtReceivePostion.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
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
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   Call InitForm_Style(Me)
   
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   If mFromACCS304 Then
      Call cmdAdd_Click
      mskBorrowNo.Text = mBorrowNo
      If Not ListBorrow Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
         obj.tag = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
         obj.tag = ""
      End If
   Next
   
   mTmpRvAmt = ""
   cboReceiveName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearBorrow()
On Error GoTo ErrHandle
   
   mBorrowID = ""
   txtBorrowDate.Text = ""
   txtBorrowName.Text = ""
   txtBorrowPos.Text = ""
   txtBorrowDesc.Text = ""
   txtApproveAmt.Text = ""
   txtDueDate.Text = ""
   txtBorrowAmt.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearBorrow")
   Err.Raise gErrhandler.LastErrNo, "ClearBorrow", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
                  obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
         
         mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName.Text = gUser.ORG_NAME
         mskOrgCode.tag = gUser.ORG_ID
         cboReceiveName.Enabled = False
         txtReceivePostion.Enabled = False
         
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
                  obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         cboReceiveName.Enabled = False
         txtReceivePostion.Enabled = False
         
         If gUser.ORG_ID <> mskOrgCode.tag Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If
         
         If mRvID <> "" Then
            cmdDetailAccount.Visible = True
            cmdDetailAccount.Enabled = True
         Else
            cmdDetailAccount.Visible = False
            cmdDetailAccount.Enabled = False
         End If
         
      ' ADD
      Case Add
         mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName.Text = gUser.ORG_NAME
         mskOrgCode.tag = gUser.ORG_ID
         
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         
         txtRvNo.Enabled = True
         mskDate(CA_RV_DATE).Enabled = True
         cmdDate(CA_RV_DATE).Enabled = True
         mskBorrowNo.Enabled = True
         cmdBorrow.Enabled = True
         txtRvAmt.Enabled = True
         cboReceiveName.Enabled = True
         txtReceivePostion.Enabled = True
         
          cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
         
         mLock.UnlockUI
         If mskDate(0).Enabled And mskDate(0).Visible Then
            mskDate(0).SetFocus
         End If
         
      ' EDIT
      Case edit
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         
         txtRvNo.Enabled = True
         mskDate(CA_RV_DATE).Enabled = True
         cmdDate(CA_RV_DATE).Enabled = True
         mskBorrowNo.Enabled = False
         cmdBorrow.Enabled = False
         txtRvAmt.Enabled = True
         cboReceiveName.Enabled = True
         txtReceivePostion.Enabled = True
         
         mLock.UnlockUI
         If mskDate(0).Enabled And mskDate(0).Visible Then
            mskDate(0).SetFocus
         End If
         
          cmdDetailAccount.Visible = False
            cmdDetailAccount.Enabled = False
      
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   ValidateMainData = False
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRvNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, lblRvNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRvNo.Enabled Then
         txtRvNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_RV_DATE).Text, lblDate(CA_RV_DATE).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(CA_RV_DATE).Enabled Then
         mskDate(CA_RV_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskBorrowNo.Text = mInitBorrowNo Then
      MsgBox GetMsg(Missing_Data, lblBorrowNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskBorrowNo.Enabled Then
         mskBorrowNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(mBorrowID) = 0 Then
      If Not ListBorrow Then
         mLock.UnlockUI
         If mskBorrowNo.Enabled Then
            mskBorrowNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CA_RV_DATE).Text, txtBorrowDate.Text, "วันที่ใบรับใบสำคัญเงินรองจ่าย", "วันที่สัญญาเงินยืมทดรองจ่าย", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate(CA_RV_DATE).Enabled Then
         mskDate(CA_RV_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtRvAmt.Text, lblRvAmt.Caption, True, True) Then
      mLock.UnlockUI
      If txtRvAmt.Enabled Then
         txtRvAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Not AccValidate_Number_FromTo(txtRvAmt.Text, txtApproveAmt.Text, "จำนวนเงิน", "จำนวนเงินที่อนุมัติ", True, True) Then
'      mLock.UnlockUI
'      If txtRvAmt.Enabled Then
'         txtRvAmt.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Len(cboReceiveName.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblReceiveName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboReceiveName.Enabled Then
         cboReceiveName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   
   mCompleteFlag = ""
   If CDbl(txtRvAmt.Text) >= CDbl(txtApproveAmt.Text) Then
      mCompleteFlag = COMPLETE_FLAG_Y
'      If MsgBox("ใบสำคัญของสัญญามีมูลค่าครบตามจำนวนเงินยืมแล้ว ต้องการปิดสัญญายืมหรือไม่", vbYesNo + vbQuestion, "ยืนยัน") = vbYes Then
'         mCompleteFlag = COMPLETE_FLAG_Y
'      Else
'         mCompleteFlag = COMPLETE_FLAG_N
'      End If
   Else
      mCompleteFlag = COMPLETE_FLAG_N
   End If
   
   If Not AccValidate_Lengh(cboReceiveName.Text, lblReceiveName.Caption, 1, 100, True, True) Then
      mLock.UnlockUI
      If cboReceiveName.Enabled Then
         cboReceiveName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtReceivePostion.Text, lblReceivePostion.Caption, 1, 100, True, True) Then
      mLock.UnlockUI
      If txtReceivePostion.Enabled Then
         txtReceivePostion.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Dim clsV As clsValidateCboOfficer
   Set clsV = New clsValidateCboOfficer
   Call clsV.AddCombo(cboReceiveName)
   If Not clsV.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal() As Boolean
On Error GoTo ErrHandle
   
   LookUpAccJournal = False
   
   Dim i As Integer
   Dim strBudgetYear As String
   Dim strOrgID As String
   Dim strJournalDate As String
   Dim strJournalDesc As String
   Dim strEfType As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strAccID As String
   Dim strTmpEfType As String
   
   If Not ListRVForJournal Then
      GoTo BEFORE_EXIT
   End If
   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
   For i = 1 To mCArrayJournal.ItemCount
      strBudgetYear = mCArrayJournal(i, GCOL_JR.C_JR_BUDGET_YEAR)
      strOrgID = mskOrgCode.tag
      strJournalDate = DateDMY2YMD(mskDate(CA_RV_DATE).Text)
      strJournalDesc = mCArrayJournal(i, GCOL_JR.C_JR_JOURNAL_DESC)
      strEfType = mCArrayJournal(i, GCOL_JR.C_JR_EF_TYPE)
      strJrFlag = mCArrayJournal(i, GCOL_JR.C_JR_JR_FLAG)
      strJrAmt = mCArrayJournal(i, GCOL_JR.C_JR_JR_AMT)
      strAccID = mCArrayJournal(i, GCOL_JR.C_JR_ACC_ID)
      
      If strEfType <> strTmpEfType Then
         Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
      End If
      
      Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, strAccID, "", "", "")
      strTmpEfType = strEfType
   Next i
   
   If Not mClsJournal.ShowLookUpAccJR Then
      GoTo BEFORE_EXIT
   End If
   
   LookUpAccJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function GetRV() As Boolean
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
   Dim cls As clsPipeData
   Dim strTmp As String
   
   Dim strRvID As String
   
   GetRV = False
   
   strServiceName = "A3_GetRV"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRvID = mRvID
   
   If Not SASDAddVar(gSaSc, lngSin, "RV_ID", strRvID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = Format_Org(SASDGetValue(gSaSc, lngSout, "ORG_CODE"))
   txtOrgName.Text = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   mskOrgCode.tag = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   txtRvNo.Text = SASDGetValue(gSaSc, lngSout, "RV_NO")
   mRvID = SASDGetValue(gSaSc, lngSout, "RV_ID")
   mskDate(CA_RV_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "RV_DATE"))
   mskBorrowNo.Text = SASDGetValue(gSaSc, lngSout, "BORROW_DOC_NO")
   mBorrowID = SASDGetValue(gSaSc, lngSout, "BORROW_ID")
   txtBorrowDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "BORROW_DOC_DATE"))
   txtBorrowName.Text = SASDGetValue(gSaSc, lngSout, "BORROW_NAME")
   txtBorrowPos.Text = SASDGetValue(gSaSc, lngSout, "BORROW_POS")
   txtBorrowDesc.Text = SASDGetValue(gSaSc, lngSout, "BORROW_DESC")
   txtApproveAmt.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "APPROVE_AMT"))
   txtDueDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DUE_DATE"))
   mTmpRvAmt = Format_Number(SASDGetValue(gSaSc, lngSout, "RV_AMT"))
   txtRvAmt.Text = mTmpRvAmt
   mTmpTotalRvAmt = Format_Number(SASDGetValue(gSaSc, lngSout, "TOTAL_RV_AMT"))
   txtBorrowAmt.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "BORROW_AMT"))
   cboReceiveName.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_NAME")
   txtReceivePostion.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_POS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   GetRV = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetRV")
   Err.Raise gErrhandler.LastErrNo, "GetRV", gErrhandler.LastErrMsg
End Function

Private Function InsertRV() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strRvNo As String
   Dim strRvDate As String
   Dim strBorrowID As String
   Dim strRvAmt As String
   Dim strUserFullname As String
   Dim strBudgetYear As String
   Dim strCompleteFlag As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   
   InsertRV = False
   
   strServiceName = "A3_InsRV"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strRvNo = Trim$(txtRvNo.Text)
   strRvDate = DateDMY2YMD(mskDate(CA_RV_DATE).Text)
   strBorrowID = mBorrowID
   strRvAmt = UnFormat_Number(txtRvAmt.Text)
   strUserFullname = gUser.FirstName & " " & gUser.LastName
   'strBudgetYear = GetBudgetYear(mskDate(CA_RV_DATE).Text)
   strCompleteFlag = mCompleteFlag
   strReceiveName = cboReceiveName.Text
   strReceivePos = txtReceivePostion.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_NO", strRvNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_DATE", strRvDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", strBorrowID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_AMT", strRvAmt) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USER_FULLNAME", strUserFullname) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mJournalBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMPLETE_FLAG", strCompleteFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mClsJournal.AddVar_InsAcc(lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mRvID = SASDGetValue(gSaSc, lngSout, "RV_ID")
   
   InsertRV = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertRV")
   Err.Raise gErrhandler.LastErrNo, "InsertRV", gErrhandler.LastErrMsg
End Function

Private Function UpdateRV() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strRvID As String
   Dim strOrgID As String
   Dim strRvNo As String
   Dim strRvDate As String
   Dim strBorrowID As String
   Dim strRvAmt As String
   Dim strUserFullname As String
   Dim strBudgetYear As String
   Dim strCompleteFlag As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   
   UpdateRV = False
   
   strServiceName = "A3_UpdRV"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRvID = mRvID
   strOrgID = mskOrgCode.tag
   strRvNo = Trim$(txtRvNo.Text)
   strRvDate = DateDMY2YMD(mskDate(CA_RV_DATE).Text)
   strBorrowID = mBorrowID
   strRvAmt = UnFormat_Number(txtRvAmt.Text)
   strUserFullname = gUser.FirstName & " " & gUser.LastName
   'strBudgetYear = GetBudgetYear(mskDate(CA_RV_DATE).Text)
   strCompleteFlag = mCompleteFlag
   strReceiveName = cboReceiveName.Text
   strReceivePos = txtReceivePostion.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "RV_ID", strRvID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_NO", strRvNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_DATE", strRvDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", strBorrowID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_AMT", strRvAmt) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USER_FULLNAME", strUserFullname) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mJournalBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMPLETE_FLAG", strCompleteFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mClsJournal.AddVar_InsAcc(lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateRV = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRV")
   Err.Raise gErrhandler.LastErrNo, "UpdateRV", gErrhandler.LastErrMsg
End Function

Private Function DeleteRV() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strRvID As String
   Dim strOrgID As String
   Dim strRvNo As String
   Dim strRvDate As String
   Dim strBorrowID As String
   Dim strRvAmt As String
   Dim strUserFullname As String
   
   DeleteRV = False
   
   strServiceName = "A3_DelRV"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRvID = mRvID
   strOrgID = mskOrgCode.tag
   strRvNo = txtRvNo.Text
   strRvDate = DateDMY2YMD(mskDate(CA_RV_DATE).Text)
   strBorrowID = mBorrowID
   strRvAmt = UnFormat_Number(txtRvAmt.Text)
   strUserFullname = gUser.FirstName & " " & gUser.LastName
   
   If Not SASDAddVar(gSaSc, lngSin, "RV_ID", strRvID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_NO", strRvNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_DATE", strRvDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", strBorrowID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_AMT", strRvAmt) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USER_FULLNAME", strUserFullname) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteRV = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteRV")
   Err.Raise gErrhandler.LastErrNo, "DeleteRV", gErrhandler.LastErrMsg
End Function

Private Function ListRVForJournal() As Boolean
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
   Dim cls As clsPipeData
   
   Dim strBorrowID As String
   Dim strRvDate As String
   Dim strRvAmt As String
   
   ListRVForJournal = False
   
   strServiceName = "A3_LstRVForJournal"
   
   Set mCArrayJournal = New CgrdArray
   mCArrayJournal.Init (GCOL_JR.C_JR_COUNT)
   mCArrayJournal.Clear

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strBorrowID = mBorrowID
   strRvDate = DateDMY2YMD(mskDate(CA_RV_DATE).Text)
   strRvAmt = UnFormat_Number(txtRvAmt.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", strBorrowID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_DATE", strRvDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RV_AMT", strRvAmt) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL_JR.C_JR_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL_JR.C_JR_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL_JR.C_JR_JOURNAL_DESC, "JOURNAL_DESC")
      Call .SetValue(GCOL_JR.C_JR_EF_TYPE, "EF_TYPE")
      Call .SetValue(GCOL_JR.C_JR_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL_JR.C_JR_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL_JR.C_JR_JR_FLAG, "JR_FLAG")
      Call .SetValue(GCOL_JR.C_JR_JR_AMT, "JR_AMT")
      
      For i = 1 To lngRowCount
         strData(GCOL_JR.C_JR_JOURNAL_DESC) = .GetValue(GCOL_JR.C_JR_JOURNAL_DESC)
         strData(GCOL_JR.C_JR_EF_TYPE) = .GetValue(GCOL_JR.C_JR_EF_TYPE)
         strData(GCOL_JR.C_JR_BUDGET_YEAR) = .GetValue(GCOL_JR.C_JR_BUDGET_YEAR)
         strData(GCOL_JR.C_JR_ACC_ID) = .GetValue(GCOL_JR.C_JR_ACC_ID)
         strData(GCOL_JR.C_JR_JR_FLAG) = .GetValue(GCOL_JR.C_JR_JR_FLAG)
         strData(GCOL_JR.C_JR_JR_AMT) = .GetValue(GCOL_JR.C_JR_JR_AMT)
         
         If i = 1 Then
            mJournalBudgetYear = strData(GCOL_JR.C_JR_BUDGET_YEAR)
         End If
         
         If Not mCArrayJournal.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   ListRVForJournal = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRVForJournal")
   Err.Raise gErrhandler.LastErrNo, "ListRVForJournal", gErrhandler.LastErrMsg
End Function

Private Function ListBorrow() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strOrgID As String
   Dim strDocNo As String

   ListBorrow = False
   
   strServiceName = "A3_LstBorrow"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_FOR_RV
   strOrgID = mskOrgCode.tag
   strDocNo = mskBorrowNo.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO_FROM", strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, "สัญญาเงินยืมทดรองจ่าย") Then
      GoTo BEFORE_EXIT
   End If
   
   mBorrowID = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BORROW_ID"))
   txtBorrowDate.Text = ThaiDate(GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "DOC_DATE")))
   txtBorrowName.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BORROW_NAME"))
   txtBorrowPos.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BORROW_POS"))
   txtBorrowDesc.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BORROW_DESC"))
   txtApproveAmt.Text = Format_Number(GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "APPROVE_AMT")))
   txtDueDate.Text = ThaiDate(GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "DUE_DATE")))
   txtBorrowAmt.Text = Format_Number(GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BORROW_AMT")))
   
   ListBorrow = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListBorrow")
   Err.Raise gErrhandler.LastErrNo, "ListBorrow", gErrhandler.LastErrMsg
End Function
