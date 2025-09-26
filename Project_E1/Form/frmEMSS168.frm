VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS168 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7995
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ปรับปรุงการซื้อกรมธรรม์"
      Height          =   375
      Left            =   6345
      TabIndex        =   25
      Top             =   6720
      Width           =   2310
   End
   Begin VB.CommandButton cmdCancelInsurPurchase 
      Caption         =   "ยกเลิกปรับปรุงการซื้อกรมธรรม์"
      Height          =   375
      Left            =   6345
      TabIndex        =   26
      Top             =   6720
      Width           =   2550
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   27
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5070
      TabIndex        =   24
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3780
      TabIndex        =   72
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2490
      TabIndex        =   22
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1260
      TabIndex        =   21
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   20
      Top             =   6720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   40
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdDoc_NO 
         Caption         =   "..."
         Height          =   300
         Left            =   3480
         TabIndex        =   59
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdCompany 
         Caption         =   "..."
         Height          =   300
         Left            =   8580
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   11040
         Style           =   1  'Graphical
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   630
         Width           =   345
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   9090
         Style           =   1  'Graphical
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   630
         Width           =   345
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   90
         TabIndex        =   57
         Top             =   6120
         Width           =   11490
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   540
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3510
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   120
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   65
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5670
            TabIndex        =   64
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   63
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   0
            TabIndex        =   62
            Top             =   120
            Width           =   435
         End
      End
      Begin EMS.SmartTextBox txtTotal 
         Height          =   315
         Left            =   10020
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   4365
         Width           =   1575
         _ExtentX        =   2778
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5715
         Style           =   1  'Graphical
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   240
         Width           =   345
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1455
         Left            =   90
         TabIndex        =   43
         Top             =   4665
         Width           =   11565
         Begin VB.ComboBox cboInsurPrice 
            Height          =   315
            Left            =   8670
            TabIndex        =   12
            Top             =   600
            Width           =   1515
         End
         Begin VB.ComboBox cboInsurType 
            Height          =   315
            Left            =   5160
            TabIndex        =   11
            Top             =   600
            Width           =   1755
         End
         Begin VB.CommandButton cmdAddInsur_NO 
            Caption         =   "บันทึกเลขที่กรมธรรม์"
            Height          =   375
            Left            =   330
            TabIndex        =   13
            Top             =   945
            Width           =   1785
         End
         Begin VB.CommandButton cmdRentGroup 
            Caption         =   "..."
            Height          =   300
            Left            =   6990
            Style           =   1  'Graphical
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   180
            Width           =   345
         End
         Begin VB.CommandButton cmdEquip 
            Caption         =   "..."
            Height          =   300
            Left            =   2100
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   330
            Left            =   10260
            TabIndex        =   17
            Top             =   960
            Width           =   1245
         End
         Begin EMS.SmartTextBox txtEquipCode 
            Height          =   315
            Left            =   1320
            TabIndex        =   7
            Top             =   180
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEquipName 
            Height          =   315
            Left            =   2520
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   180
            Width           =   2400
            _ExtentX        =   4233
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
         Begin EMS.SmartTextBox txtRentGroupName 
            Height          =   315
            Left            =   7380
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   180
            Width           =   2805
            _ExtentX        =   4948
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
         Begin EMS.SmartTextBox txtRentGroupCode 
            Height          =   315
            Left            =   6270
            TabIndex        =   8
            Top             =   180
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtQty 
            Height          =   315
            Left            =   1335
            TabIndex        =   9
            Top             =   585
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtUnit 
            Height          =   315
            Left            =   2955
            TabIndex        =   10
            Top             =   570
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   20
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   -1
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
            Left            =   5160
            TabIndex        =   14
            Top             =   990
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtSum 
            Height          =   315
            Left            =   7950
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   990
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtShowCount 
            Height          =   315
            Left            =   2190
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   990
            Width           =   735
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
         Begin EMS.SmartTextBox txtShowUnit 
            Height          =   315
            Left            =   2955
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   990
            Width           =   735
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
         Begin VB.CommandButton cmdSaveList 
            Caption         =   "บันทึกรายการ"
            Height          =   330
            Left            =   10260
            TabIndex        =   18
            Top             =   180
            Width           =   1245
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   330
            Left            =   10260
            TabIndex        =   15
            Top             =   180
            Width           =   1245
         End
         Begin VB.CommandButton cmdCancelList 
            Caption         =   "ยกเลิกรายการ"
            Height          =   330
            Left            =   10260
            TabIndex        =   19
            Top             =   570
            Width           =   1245
         End
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   330
            Left            =   10260
            TabIndex        =   16
            Top             =   570
            Width           =   1245
         End
         Begin VB.Label lblInsurType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทกรมธรรม์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3870
            TabIndex        =   66
            Top             =   615
            Width           =   1230
         End
         Begin VB.Label lblInsurPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรถ/ขนาด/ที่นั่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7020
            TabIndex        =   56
            Top             =   600
            Width           =   1590
         End
         Begin VB.Label lblUnit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2250
            TabIndex        =   53
            Top             =   585
            Width           =   645
         End
         Begin VB.Label lblPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคาหน่วยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4200
            TabIndex        =   52
            Top             =   990
            Width           =   930
         End
         Begin VB.Label lblBath 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   7
            Left            =   6585
            TabIndex        =   51
            Top             =   990
            Width           =   285
         End
         Begin VB.Label lblSum 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคารวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   6
            Left            =   7290
            TabIndex        =   50
            Top             =   990
            Width           =   630
         End
         Begin VB.Label lblBath 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   5
            Left            =   9375
            TabIndex        =   49
            Top             =   990
            Width           =   285
         End
         Begin VB.Label lblQty 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   765
            TabIndex        =   48
            Top             =   585
            Width           =   495
         End
         Begin VB.Label lblRentGroup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4995
            TabIndex        =   47
            Top             =   180
            Width           =   1215
         End
         Begin VB.Label lblEquip 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   60
            TabIndex        =   46
            Top             =   180
            Width           =   1200
         End
      End
      Begin EMS.SmartTextBox txtDoc_NO 
         Height          =   315
         Left            =   1185
         TabIndex        =   0
         Top             =   240
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4425
         TabIndex        =   1
         Top             =   240
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2925
         Left            =   90
         TabIndex        =   6
         Top             =   1455
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   5159
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         UseEvenOddColor =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         BackColorBkg    =   16777215
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS168.frx":0000
         FormatStyle(2)  =   "frmEMSS168.frx":00E0
         FormatStyle(3)  =   "frmEMSS168.frx":023C
         FormatStyle(4)  =   "frmEMSS168.frx":02EC
         FormatStyle(5)  =   "frmEMSS168.frx":03A0
         FormatStyle(6)  =   "frmEMSS168.frx":0478
         FormatStyle(7)  =   "frmEMSS168.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS168.frx":0550
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1185
         TabIndex        =   30
         Top             =   630
         Width           =   4860
         _ExtentX        =   8573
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   7800
         TabIndex        =   4
         Top             =   630
         Width           =   1275
         _ExtentX        =   2249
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
         Index           =   2
         Left            =   9750
         TabIndex        =   5
         Top             =   630
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtCompanyCode 
         Height          =   315
         Left            =   7800
         TabIndex        =   2
         Top             =   240
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtCompanyName 
         Height          =   315
         Left            =   9000
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   240
         Width           =   2640
         _ExtentX        =   4657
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
      Begin VB.Label lblUpdEquipStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยังไม่ปรับปรุงทะเบียนเครื่องจักรกล"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   1170
         TabIndex        =   71
         Top             =   1080
         Width           =   2445
      End
      Begin VB.Label lblCompany 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสบริษัทประกันภัย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6330
         TabIndex        =   58
         Top             =   240
         Width           =   1410
      End
      Begin VB.Label lblEndDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   9495
         TabIndex        =   68
         Top             =   630
         Width           =   180
      End
      Begin VB.Label lblStartDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระยะเวลาคุ้มครอง วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6120
         TabIndex        =   67
         Top             =   630
         Width           =   1605
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         Height          =   195
         Left            =   9585
         TabIndex        =   55
         Top             =   4410
         Width           =   465
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   330
         TabIndex        =   45
         Top             =   630
         Width           =   810
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4035
         TabIndex        =   42
         Top             =   240
         Width           =   315
      End
      Begin VB.Label lblDoc_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบสั่งซื้อ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   225
         TabIndex        =   41
         Top             =   240
         Width           =   915
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   29
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS168"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS168"
Private Const SCREEN_ID = "EMSS168"
Private Const TITLE_NAME = "การจัดซื้อกรมธรรม์ประกันภัย"

Private Const CONST_INSUR_CODE = 0
Private Const CONST_INSUR_NAME = 1
Private Const CONST_GRP_NAME = 2
Private Const CONST_FULLNAME = 3
Private Const CONST_INSUR_PRICE = 4
Private Const CONST_INSUR_PRICE_1 = 5
Private Const CONST_INSUR_PRICE_2 = 6
Private Const CONST_INSUR_PRICE_3 = 7
Private Const CONST_INSUR_PRICE_3_PLUS = 8


Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private iModeDetail As Enum_ScrMode
Private CountAct As Long

Private mCGridEx As CGridEX
Private mCArray_Header As CgrdArray
Private mCArray_Detail As CgrdArray
Private mCArray_InsurPrice As CgrdArray

Private Const CONST_COL_COUNT_HEADER = 15
Private Const CONST_COL_COUNT_DETAIL = 15
Private Const CONST_COL_COUNT_INSUR_PRICE = 4

Private mCboInsurLawType As CgrdArray
Private mCboInsurClsType As CgrdArray

Private InsurPurchaseID As String
Private DocNO As String
Private CompanyCode As String
Private CompanyName As String
Private Price As String
Private mColInsur As Collection
Private FlagApprInsurPurchase As Boolean
Private Appr As Boolean
Private Cancel As Boolean
Private mOldDocNo As String
Private mSTATUS As String
Private Enum COL_INSUR
   INSUR_ED_ID
   Insur_Purc_D_ID
   Insur_NO
   DOH_ID
   INSUR_EFF_DATE
   INSUR_EXP_DATE
   INSUR_EQ_FILE_ID
   OLD_INSUR_TYPE
   OLD_INSUR_NO
   OLD_INSUR_EFF_DATE
   OLD_INSUR_EXP_DATE
   OLD_INSUR_EQ_FILE_ID
   OLD_INSUR_PRICE_CODE
   OLD_INSUR_PRICE
   OLD_INSUR_COP_CODE
   Insur_Send_ID
   count
End Enum
Private Enum Header
   INSUR_PURC_ID = 0
   doc_no
   DOC_DATE
   INSUR_COP_CODE
   Insur_Cop_Name
   Budget_EQ_Type
   Upd_Equip_Status
   Remark
   EFF_DATE
   Exp_Date
   Create_User
   CREATE_DATETIME
   Update_User
   UPDATE_DATETIME
   INSUR_COP_ADDR
End Enum

Private Enum detail
   ORDER_NO = 0
   Quantity
   Insur_EQ_Cnt
   Unit_Name
   Rent_name
   Insur_Price_Code
   Insur_Price
   TOTAL_PRICE
   Insur_Purc_D_ID
   EQ_Code
   EQ_Name
   Rent_Code
   Insur_Type
   Insur_count
   Insur_Code
End Enum

Private Enum InsurPrice
   Insur_Price_Code = 0
   Insur_Price_Name
   Insur_Grp_Name
   Insur_Fullname
End Enum

Public Property Get gHeader() As CgrdArray
   Set gHeader = mCArray_Header
End Property
Public Property Get gDetail() As CgrdArray
   Set gDetail = mCArray_Detail
End Property

'==================================== SUB PROGRAM ==============================

Private Sub ClearFieldN_Non_Header()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> txtDoc_NO.Name Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next obj

   lblUpdEquipStatus.Caption = ""
   mSTATUS = ""
   cmdConfirm.Visible = False
   cmdCancelInsurPurchase.Visible = False
   cmdAddInsur_NO.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle

   Call ClearFieldN_Non_Header
   txtDoc_NO.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle

   txtEquipCode.Text = ""
   txtEquipName.Text = ""
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   txtQty.Text = ""
   txtUnit.Text = ""
   cboInsurType.Text = ""
   cboInsurPrice.Text = ""
   txtPrice.Text = ""
   txtSum.Text = ""
   txtShowCount.Text = ""
   txtShowUnit.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).enabled = pFlag
      mskDate(i).enabled = pFlag
   Next
   
   txtCompanyCode.Locked = Not pFlag
   cmdCompany.enabled = pFlag
   txtRemark.Locked = Not pFlag
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlDetail(pFlag As Boolean)
On Error GoTo ErrHandle

   txtEquipCode.Locked = Not pFlag
   cmdEquip.enabled = pFlag
   txtRentGroupCode.Locked = Not pFlag
   cmdRentGroup.enabled = pFlag
   txtQty.Locked = Not pFlag
   txtUnit.Locked = Not pFlag
   cboInsurType.enabled = pFlag
   cboInsurPrice.enabled = pFlag
   txtShowCount.Locked = Not pFlag
   txtShowUnit.Locked = Not pFlag
   txtPrice.Locked = Not pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Public Sub SetModeDetail(pMode As Enum_ScrMode)
On Error GoTo ErrHandle


   Select Case pMode
      Case Initial
         grdData.enabled = True
         cmdAddList.Visible = True: cmdAddList.enabled = False
         cmdEditList.Visible = True: cmdEditList.enabled = False
         cmdDeleteList.Visible = True: cmdDeleteList.enabled = False
         cmdSaveList.Visible = False
         cmdCancelList.Visible = False
         
      Case Add
         grdData.enabled = False
         cmdAddList.Visible = False
         cmdAddList.enabled = False
         cmdEditList.Visible = False
         cmdDeleteList.Visible = False
         cmdSaveList.Visible = True
         cmdCancelList.Visible = True
         cmdAddInsur_NO.enabled = False
      Case Ready
         If mCArray_Detail.ItemCount > 0 Then
            grdData.enabled = True
            cmdAddList.Visible = True: cmdAddList.enabled = True
            cmdEditList.Visible = True: cmdEditList.enabled = True
            cmdDeleteList.Visible = True: cmdDeleteList.enabled = True
            cmdSaveList.Visible = False
            cmdCancelList.Visible = False
         Else
            grdData.enabled = True
            cmdAddList.Visible = True: cmdAddList.enabled = True
            cmdEditList.Visible = True: cmdEditList.enabled = False
            cmdDeleteList.Visible = True: cmdDeleteList.enabled = False
            cmdSaveList.Visible = False
            cmdCancelList.Visible = False
         End If
         cmdAddInsur_NO.enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function CDbl_EX(strtemp As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strtemp) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strtemp)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   Err.Raise gErrhandler.LastErrNo, "CDbl_EX", gErrhandler.LastErrMsg
End Function
Private Function ValidateData_Ingrid() As Boolean
On Error GoTo ErrHandle
ValidateData_Ingrid = False
   Dim i As Long
   
   For i = 1 To mCArray_Detail.ItemCount
      If mCArray_Detail(i, detail.Insur_EQ_Cnt) = "0" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ข้อมูลการบันทึกเลขที่กรมธรรม์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         
         mLock.UnlockUI
         If cmdAddInsur_NO.enabled Then cmdAddInsur_NO.SetFocus
         GoTo BEFORE_EXIT
      End If
   Next i
ValidateData_Ingrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Ingrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Ingrid", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtDoc_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDoc_NO.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , lblDocDate.Caption) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtCompanyName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสบริษัทประกันภัย", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCompanyCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, True, , "วันที่เริ่มต้นคุ้มครอง", , False) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(2).Text, True, , "วันที่สิ้นสุดคุ้มครอง", , False) Then
      mLock.UnlockUI
      If mskDate(2).enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(1).Text, mskDate(2).Text, "วันที่เริ่มต้นคุ้มครอง", "วันที่สิ้นสุดคุ้มครอง", False) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.ItemCount > 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดการจัดซื้อกรมธรรม์ประกันภัย", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdSaveList.Visible Then
         cmdSaveList.SetFocus
      ElseIf cmdAddList.enabled Then
         cmdAddList.SetFocus
      ElseIf txtEquipCode.enabled Then
         txtEquipCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDataDetail() As Boolean
On Error GoTo ErrHandle

   ValidateDataDetail = False

   If Trim$(txtEquipName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEquip.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEquipCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRentGroupName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtQty.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblQty.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtQty.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(txtQty.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblQty.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtQty.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtUnit.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblUnit.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtUnit.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboInsurType) = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblInsurType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboInsurType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboInsurPrice) = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblInsurPrice.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboInsurPrice.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPrice.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPrice.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(txtPrice.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblPrice.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPrice.Text) <> "" Then
      If Not CheckNumberFloating(txtPrice.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblPrice.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtPrice.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If


   ValidateDataDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid()
On Error GoTo ErrHandle
   Dim row As Long
   row = grdData.row
   If mCArray_Detail.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If row <= 0 Then GoTo BEFORE_EXIT
   
   txtEquipCode.Text = mCArray_Detail.data(row, detail.EQ_Code)
   txtEquipName.Text = mCArray_Detail.data(row, detail.EQ_Name)
   txtRentGroupCode.Text = mCArray_Detail.data(row, detail.Rent_Code)
   txtRentGroupName.Text = mCArray_Detail.data(row, detail.Rent_name)
   txtQty.Text = mCArray_Detail.data(row, detail.Quantity)
   txtUnit.Text = mCArray_Detail.data(row, detail.Unit_Name)
   cboInsurType.Text = mCArray_Detail.data(row, detail.Insur_Type)
   cboInsurPrice.Text = mCArray_Detail.data(row, detail.Insur_Price_Code)
   txtPrice.Text = mCArray_Detail.data(row, detail.Insur_Price)
   txtSum.Text = Format_Number((val(Format_Number(Trim$(txtPrice.Text), 2, False)) * val(Trim$(txtQty.Text))), 2, True)
   txtShowCount.Text = mCArray_Detail.data(row, detail.Insur_EQ_Cnt)
   txtShowUnit.Text = mCArray_Detail.data(row, detail.Unit_Name)

   If mCArray_Detail(grdData.row, detail.Insur_Purc_D_ID) = "" Then
      cmdAddInsur_NO.enabled = False
   Else:
      cmdAddInsur_NO.enabled = cBoolTag(cmdAddInsur_NO.tag)
   End If
   Call ChkEnableControl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub
Private Sub ChkEnableControl()
On Error GoTo ErrHandle

   Dim value As Boolean
   value = iModeDetail = Ready
   If val(mCArray_Detail(grdData.row, detail.Insur_EQ_Cnt)) > 0 Then value = False
   
   txtEquipCode.Locked = Not value
   cmdEquip.enabled = value
   txtRentGroupCode.Locked = Not value
   cmdRentGroup.enabled = value
   txtQty.Locked = Not value
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkEnableControl")
   Err.Raise gErrhandler.LastErrNo, "ChkEnableControl", gErrhandler.LastErrMsg
End Sub
Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray_Detail = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
  
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บันทึก", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรถ / ขนาด / ที่นั่ง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาหน่วยละ(บาท)", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม(บาท)", 2, jgexAlignRight)
   m_TotalWidth = 13
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray_Detail.init(CONST_COL_COUNT_DETAIL)
   Call mCGridEx.InitObject(grdData, mCArray_Detail, , False)
   
   grdData.Columns(detail.ORDER_NO + 1).Width = 885
   grdData.Columns(detail.Quantity + 1).Width = 1035
   grdData.Columns(detail.Insur_EQ_Cnt + 1).Width = 1035
   grdData.Columns(detail.Unit_Name + 1).Width = 1125
   grdData.Columns(detail.Rent_name + 1).Width = 3375
   grdData.Columns(detail.Insur_Price_Code + 1).Width = 2115
   grdData.Columns(detail.Insur_Price + 1).Width = 1770
   grdData.Columns(detail.TOTAL_PRICE + 1).Width = 1770

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Function

Private Function LoadCboInsurType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData(1) As String
Dim i As Long
Dim Index As Long
Dim lCols As Long
Dim bEOF As Boolean
Dim lng_Code As Long
Dim lng_Name As Long
Dim lng_Price As Long
Dim lng_price1 As Long
Dim lng_price2 As Long
Dim lng_price3 As Long
Dim lng_price3plus As Long
Dim lng_Status As Long
Dim lng_InsurGrpName As Long

Dim out_InsurGrpName As String
Dim out_Code As String
Dim out_Name As String
Dim out_Price As String
Dim out_price1 As String
Dim out_price2 As String
Dim out_price3 As String
Dim out_price3plus As String
Dim out_Status As String
Dim tmpIndex As Long
Dim dataLawType(0 To 8) As String
Dim dataClsType(0 To 8) As String


LoadCboInsurType = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstInsurPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)

   If RowCount = 0 Then GoTo BEFORE_EXIT


   out_Code = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_CODE")
   out_Name = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_NAME")
   out_InsurGrpName = SASDGetValue(gSaSc, rcode, "INSUR_GRP_NAME")

   out_Price = SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE")
   out_price1 = SASDGetValue(gSaSc, rcode, "INSUR_CLS1_PRICE")
   out_price2 = SASDGetValue(gSaSc, rcode, "INSUR_CLS2_PRICE")
   out_price3 = SASDGetValue(gSaSc, rcode, "INSUR_CLS3_PRICE")
   out_price3plus = SASDGetValue(gSaSc, rcode, "INSUR_CLS3_PRICE_PLUS")

   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")

   mLock.UnlockUI
   

   lng_InsurGrpName = 1
   lng_Code = 1
   lng_Name = 1
   lng_Status = 1
   lng_Price = 1
   lng_price1 = 1
   lng_price2 = 1
   lng_price3 = 1
   lng_price3plus = 1
   Index = 0
   Set mCboInsurClsType = New CgrdArray
   Set mCboInsurLawType = New CgrdArray
   
   mCboInsurLawType.Clear
   mCboInsurClsType.Clear
   
   Call mCboInsurClsType.init(9)
   Call mCboInsurLawType.init(9)
   For i = 0 To RowCount - 1
      dataLawType(CONST_INSUR_CODE) = GetParam(out_Code, lng_Code, bEOF)
      dataLawType(CONST_INSUR_NAME) = GetParam(out_Name, lng_Name, bEOF)
      dataLawType(CONST_GRP_NAME) = GetParam(out_InsurGrpName, lng_InsurGrpName, bEOF)
      dataLawType(CONST_FULLNAME) = dataLawType(CONST_INSUR_NAME) & " (" & dataLawType(CONST_GRP_NAME) & ")"
      
      dataClsType(CONST_INSUR_CODE) = dataLawType(CONST_INSUR_CODE)
      dataClsType(CONST_INSUR_NAME) = dataLawType(CONST_INSUR_NAME)
      dataClsType(CONST_GRP_NAME) = dataLawType(CONST_GRP_NAME)
      dataClsType(CONST_FULLNAME) = dataLawType(CONST_FULLNAME)

      dataLawType(CONST_INSUR_PRICE) = GetParam(out_Price, lng_Price, bEOF)
      dataClsType(CONST_INSUR_PRICE_1) = GetParam(out_price1, lng_price1, bEOF)
      dataClsType(CONST_INSUR_PRICE_2) = GetParam(out_price2, lng_price2, bEOF)
      dataClsType(CONST_INSUR_PRICE_3) = GetParam(out_price3, lng_price3, bEOF)
      dataClsType(CONST_INSUR_PRICE_3_PLUS) = GetParam(out_price3plus, lng_price3plus, bEOF)

      sData = GetParam(out_Status, lng_Status, bEOF)
      If sData = "Y" Then
         mCboInsurClsType.Add dataClsType
         mCboInsurLawType.Add dataLawType
      End If
NEXT_LOOP:
   Next i

LoadCboInsurType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboInsurType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboInsurType", gErrhandler.LastErrMsg
End Function
Private Function InitCboInsurPrice() As Boolean
On Error GoTo ErrHandle
Dim i As Long
   cboInsurPrice.Clear
   txtPrice.Text = ""
   For i = 1 To mCboInsurClsType.ItemCount
      If cboInsurType.Text = modConstants.INSUR_LAW_PRICE_NAME Then
         Call cboInsurPrice.AddItem(mCboInsurLawType(i, CONST_FULLNAME))
      Else
         Call cboInsurPrice.AddItem(mCboInsurClsType(i, CONST_FULLNAME))
      End If
   Next i
   
   
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboInsurPrice")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Sub LoadDataInsurType()
On Error GoTo ErrHandle

   cboInsurType.AddItem (modConstants.INSUR_LAW_PRICE_NAME)
   cboInsurType.AddItem (modConstants.INSUR_CLS1_PRICE_NAME)
   cboInsurType.AddItem (modConstants.INSUR_CLS2_PRICE_NAME)
   cboInsurType.AddItem (modConstants.INSUR_CLS3_PRICE_NAME)
   cboInsurType.AddItem (modConstants.INSUR_CLS3_PRICE_PLUS_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataInsurType")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataInsurPrice() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_INSUR_PRICE) As String
   Dim i As Long
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_InsurPriceCode As String
   Dim out_InsurPriceName As String
   Dim out_InsurGrpName As String
   Dim out_Status As String
   
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_InsurPriceCode As Long
   Dim lng_InsurPriceName As Long
   Dim lng_InsurGrpName As Long
   Dim lng_Status As Long
   Dim blnEOF As Boolean
   
   LoadDataInsurPrice = False

   Call mCArray_InsurPrice.init(CONST_COL_COUNT_INSUR_PRICE)
   mCArray_InsurPrice.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstInsurPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_InsurPriceCode = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_CODE")
   out_InsurPriceName = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_NAME")
   out_InsurGrpName = SASDGetValue(gSaSc, rcode, "INSUR_GRP_NAME")
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")
   lng_InsurPriceCode = 1
   lng_InsurPriceName = 1
   lng_InsurGrpName = 1
   lng_Status = 1
   
   For i = 0 To RowCount - 1
      pData(InsurPrice.Insur_Price_Code) = Trim$(GetParam(out_InsurPriceCode, lng_InsurPriceCode, blnEOF))
      pData(InsurPrice.Insur_Price_Name) = Trim$(GetParam(out_InsurPriceName, lng_InsurPriceName, blnEOF))
      pData(InsurPrice.Insur_Grp_Name) = Trim$(GetParam(out_InsurGrpName, lng_InsurGrpName, blnEOF))
      pData(InsurPrice.Insur_Fullname) = pData(InsurPrice.Insur_Price_Name) & " (" & pData(InsurPrice.Insur_Grp_Name) & ")"
      sData = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      If sData = "Y" Then
         mCArray_InsurPrice.Add pData
         Call cboInsurPrice.AddItem(pData(InsurPrice.Insur_Fullname))
      End If
   Next i
   
   
   LoadDataInsurPrice = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataInsurPrice")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataCompany() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim i As Long
   Dim Code As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_CompanyCode As String
   Dim out_CompanyName As String
   Dim out_Address As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_CompanyCode As Long
   Dim lng_CompanyName As Long
   Dim lng_Address As Long
   Dim blnEOF As Boolean

   LoadDataCompany = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   Code = Trim$(txtCompanyCode.Text)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_CODE", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_LstInsurCompany", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_CompanyCode = SASDGetValue(gSaSc, rcode, "INSUR_COP_CODE")
   out_CompanyName = SASDGetValue(gSaSc, rcode, "INSUR_COP_NAME")

   lng_CompanyCode = 1
   lng_CompanyName = 1
   lng_Address = 1

   CompanyCode = Trim$(GetParam(out_CompanyCode, lng_CompanyCode, blnEOF))
   CompanyName = Trim$(GetParam(out_CompanyName, lng_CompanyName, blnEOF))

   LoadDataCompany = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCompany")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Public Function LoadData_Engid(ByRef ENG_ID As String, ByRef Eng_name As String, ByRef sDetail As String, _
                              Optional isIncludeStatus As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadData_Engid = False

   Eng_name = ""
      
   sID = Trim$(ENG_ID)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT
   
   'Output Data
   If isIncludeStatus Then
      If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลรหัสเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   Eng_name = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")

   LoadData_Engid = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Engid")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Engid", gErrhandler.LastErrMsg
End Function

Public Function LoadDataRent_id(ByRef ENG_ID As String, ByRef Rent_group As String, _
                                 ByRef sDatail As String, ByRef Rent_name As String, _
                                 Optional isIncludeStatus_Yes As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sEng_id As String
Dim sRent_group As String
Dim sStatus As String
Dim sOk As String

   LoadDataRent_id = False

   Rent_name = ""

   sEng_id = Trim$(ENG_ID)
   sRent_group = Trim$(Rent_group)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sDatail) Then GoTo BEFORE_EXIT

   'Output Data
   If isIncludeStatus_Yes Then
      If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   Rent_name = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME") 'รายละเอียด

   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataPrice() As Boolean
On Error GoTo ErrHandle

   LoadDataPrice = False
   
   
   Select Case cboInsurType.Text
      Case modConstants.INSUR_LAW_PRICE_NAME
         Price = mCboInsurLawType(cboInsurPrice.listindex + 1, CONST_INSUR_PRICE)
      Case modConstants.INSUR_CLS1_PRICE_NAME
         Price = mCboInsurClsType(cboInsurPrice.listindex + 1, CONST_INSUR_PRICE_1)
      Case modConstants.INSUR_CLS2_PRICE_NAME
         Price = mCboInsurClsType(cboInsurPrice.listindex + 1, CONST_INSUR_PRICE_2)
      Case modConstants.INSUR_CLS3_PRICE_NAME
         Price = mCboInsurClsType(cboInsurPrice.listindex + 1, CONST_INSUR_PRICE_3)
      Case modConstants.INSUR_CLS3_PRICE_PLUS_NAME
         Price = mCboInsurClsType(cboInsurPrice.listindex + 1, CONST_INSUR_PRICE_3_PLUS)
   End Select
   
   LoadDataPrice = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataPrice")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataInsurPurchase() As Boolean
On Error GoTo ErrHandle
   Dim tmp As String
   Dim TmpCol As Collection
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim Rowcount2 As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   
   Dim HeaderData(CONST_COL_COUNT_HEADER) As String
   Dim DetailData() As String
   Dim arrInsur() As String
   Dim DocNO As String
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   

   LoadDataInsurPurchase = False

   Call mCArray_Header.init(CONST_COL_COUNT_HEADER)
   txtTotal.Text = "0"
   mCArray_Header.Clear
   mCArray_Detail.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   DocNO = Trim$(txtDoc_NO.Text)

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", DocNO) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_GetInsurPurchase", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   
   HeaderData(Header.INSUR_PURC_ID) = Trim$(SASDGetValue(gSaSc, rcode, "INSUR_PURC_ID"))
   HeaderData(Header.doc_no) = Trim$(SASDGetValue(gSaSc, rcode, "DOC_NO"))
   mOldDocNo = HeaderData(Header.doc_no)
   HeaderData(Header.DOC_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   HeaderData(Header.INSUR_COP_CODE) = Trim$(SASDGetValue(gSaSc, rcode, "INSUR_COP_CODE"))
   HeaderData(Header.Insur_Cop_Name) = Trim$(SASDGetValue(gSaSc, rcode, "INSUR_COP_NAME"))
   HeaderData(Header.INSUR_COP_ADDR) = Trim$(SASDGetValue(gSaSc, rcode, "INSUR_COP_ADDR"))
   HeaderData(Header.Budget_EQ_Type) = Trim$(SASDGetValue(gSaSc, rcode, "BUDGET_EQUIP_TYPE"))
   HeaderData(Header.Upd_Equip_Status) = Trim$(SASDGetValue(gSaSc, rcode, "UPD_EQUIP_STATUS"))
   HeaderData(Header.Remark) = Trim$(SASDGetValue(gSaSc, rcode, "REMARK"))
   HeaderData(Header.EFF_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "EFF_DATE"))
   HeaderData(Header.Exp_Date) = ThaiDate(SASDGetValue(gSaSc, rcode, "EXP_DATE"))
   HeaderData(Header.Create_User) = Trim$(SASDGetValue(gSaSc, rcode, "CREATE_USER"))
   HeaderData(Header.CREATE_DATETIME) = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   HeaderData(Header.Update_User) = Trim$(SASDGetValue(gSaSc, rcode, "UPDATE_USER"))
   HeaderData(Header.UPDATE_DATETIME) = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   mCArray_Header.Add HeaderData
   
   If mCArray_Header.ItemCount > 0 Then iMode = Ready: FillHeader


   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT2"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, RowCount, CONST_COL_COUNT_DETAIL, rcode) Then GoTo BEFORE_EXIT
   Set mColInsur = New Collection
   For j = 0 To RowCount - 1
      ReDim DetailData(CONST_COL_COUNT_DETAIL) As String
     Call cls.SetValue(j, "RECORD")
     DetailData(detail.ORDER_NO) = j + 1
     DetailData(detail.Insur_Purc_D_ID) = Trim$(cls.GetValue(j))
     DetailData(detail.EQ_Code) = Trim$(cls.GetValue(j))
     DetailData(detail.EQ_Name) = Trim$(cls.GetValue(j))
     DetailData(detail.Rent_Code) = Trim$(cls.GetValue(j))
     DetailData(detail.Rent_name) = Trim$(cls.GetValue(j))
     DetailData(detail.Insur_Code) = Trim$(cls.GetValue(j))
     tmp = Trim$(cls.GetValue(j))
     DetailData(detail.Insur_Price_Code) = Trim$(cls.GetValue(j))
     DetailData(detail.Insur_Price_Code) = tmp & " (" & DetailData(detail.Insur_Price_Code) & ")"
     tmp = Trim$(cls.GetValue(j))
     Select Case tmp
        Case modConstants.INSUR_LAW_PRICE_CODE: DetailData(detail.Insur_Type) = modConstants.INSUR_LAW_PRICE_NAME
        Case modConstants.INSUR_CLS1_PRICE_CODE: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS1_PRICE_NAME
        Case modConstants.INSUR_CLS2_PRICE_CODE: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS2_PRICE_NAME
        Case modConstants.INSUR_CLS3_PRICE_CODE: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS3_PRICE_NAME
        Case modConstants.INSUR_CLS3_PRICE_PLUS_CODE: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS3_PRICE_PLUS_NAME
     End Select
     DetailData(detail.Insur_Price) = Format_Number(Trim$(cls.GetValue(j)))
     DetailData(detail.Quantity) = Trim$(cls.GetValue(j))
     DetailData(detail.Unit_Name) = Trim$(cls.GetValue(j))
     DetailData(detail.TOTAL_PRICE) = Format_Number(Trim$(cls.GetValue(j)))
     DetailData(detail.Insur_EQ_Cnt) = Trim$(cls.GetValue(j))
     DetailData(detail.Insur_count) = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT[" & j & "]"))
     txtTotal.Text = Format_Number(CDbl(Format_Number(txtTotal.Text, , False)) + CDbl(Format_Number(DetailData(detail.TOTAL_PRICE), 2, True)))
     mCArray_Detail.Add DetailData
     
      Rowcount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT[" & j & "]"))
      
      ReDim arrInsur(COL_INSUR.count) As String
      arrInsur(COL_INSUR.count) = Rowcount2
      Set cls2 = New clsPipeData
      Call cls2.init(gSaSc, RowPipe, Rowcount2, COL_INSUR.count, rcode)
      Set TmpCol = New Collection
      For i = 0 To Rowcount2 - 1
         Call cls2.SetValue(i, "RECORD[" & j & "]")
         arrInsur(COL_INSUR.INSUR_ED_ID) = cls2.GetValue(i)
         arrInsur(COL_INSUR.Insur_Purc_D_ID) = cls2.GetValue(i)
         arrInsur(COL_INSUR.Insur_NO) = cls2.GetValue(i)
         arrInsur(COL_INSUR.DOH_ID) = cls2.GetValue(i)
         


         arrInsur(COL_INSUR.INSUR_EFF_DATE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.INSUR_EXP_DATE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.INSUR_EQ_FILE_ID) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_TYPE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_NO) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_EFF_DATE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_EXP_DATE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_EQ_FILE_ID) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_PRICE_CODE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_PRICE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.OLD_INSUR_COP_CODE) = cls2.GetValue(i)
         arrInsur(COL_INSUR.Insur_Send_ID) = cls2.GetValue(i)
         TmpCol.Add arrInsur
      Next i
      If i = 0 Then
         mColInsur.Add TmpCol
      Else
         mColInsur.Add TmpCol
      End If
   Next j
   mCGridEx.Rebind
   LoadDataInsurPurchase = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataInsurPurchase")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim TmpCol As Collection
   Dim doc_no As String
   Dim docDate As String
   Dim CompanyCode As String
   Dim EffDate As String
   Dim ExpDate As String
   Dim Remark As String
   Dim Status As String
   
   Dim InsurPurc_D_ID As String
   Dim EQTypeCode As String
   Dim RentGroupCode As String
   Dim InsurPriceCode As String
   Dim InsurType As String
   Dim Price As String
   Dim Qty As String
   Dim unit As String
   Dim j As Long
   Dim i As Long
   Dim RowCount As Long
   Dim insurCount As Long
   Dim blnEOF As Boolean
   Dim sData() As String
   SaveData = False

   doc_no = Trim$(txtDoc_NO.Text)
   docDate = DateDMY2YMD(mskDate(0).Text)
   CompanyCode = txtCompanyCode.Text
   EffDate = DateDMY2YMD(mskDate(1).Text)
   ExpDate = DateDMY2YMD(mskDate(2).Text)
   Remark = Trim$(txtRemark.Text)
   Status = UPD_EQUIP_STATUS_NON_CODE
   
   pSASD = gSaSc.SASDAlloc
   If FlagApprInsurPurchase = True Then
   
      '================== HEADER ==================
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_PURC_ID", mCArray_Header(1, Header.INSUR_PURC_ID)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_CODE", CompanyCode) Then GoTo BEFORE_EXIT
      

      If Appr = True Then
         If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", UPD_EQUIP_STATUS_APP_CODE) Then GoTo BEFORE_EXIT
      Else 'Cancel = True
         If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", UPD_EQUIP_STATUS_NON_CODE) Then GoTo BEFORE_EXIT
      End If
   
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_PUR_D_COUNT", mCArray_Detail.ItemCount) Then GoTo BEFORE_EXIT
   
      '================== DETAIL ==================
      For i = 1 To mCArray_Detail.ItemCount
         InsurPurc_D_ID = Trim$((mCArray_Detail(i, detail.Insur_Purc_D_ID)))
         
         Select Case Trim$((mCArray_Detail(i, detail.Insur_Type)))
            Case modConstants.INSUR_LAW_PRICE_NAME: InsurType = modConstants.INSUR_LAW_PRICE_CODE
            Case modConstants.INSUR_CLS1_PRICE_NAME: InsurType = modConstants.INSUR_CLS1_PRICE_CODE
            Case modConstants.INSUR_CLS2_PRICE_NAME: InsurType = modConstants.INSUR_CLS2_PRICE_CODE
            Case modConstants.INSUR_CLS3_PRICE_NAME: InsurType = modConstants.INSUR_CLS3_PRICE_CODE
            Case modConstants.INSUR_CLS3_PRICE_PLUS_NAME: InsurType = modConstants.INSUR_CLS3_PRICE_PLUS_CODE
         End Select
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_PURC_D_ID", InsurPurc_D_ID, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_TYPE", InsurType, i) Then GoTo BEFORE_EXIT
         
         If Appr = True Then
            InsurPriceCode = Trim$((mCArray_Detail(i, detail.Insur_Code)))
            Price = Format_Number(Trim$(mCArray_Detail(i, detail.Insur_Price)), 2, False)
         
            If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_PRICE_CODE", InsurPriceCode, i) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_PRICE", Price, i) Then GoTo BEFORE_EXIT
         End If
      Next i
   
      If Appr = True Then
         If Not modUtil.CallService(gSaSc, "E1_ApprInsurPurchase", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      Else 'Cancel = True
         If Not modUtil.CallService(gSaSc, "E1_CancelInsurPurchase", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      End If
      
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Else
   
      '================== HEADER ==================
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", doc_no) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", docDate) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_CODE", CompanyCode) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EFF_DATE", EffDate) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EXP_DATE", ExpDate) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", Status) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", mCArray_Detail.ItemCount) Then GoTo BEFORE_EXIT

      '================== DETAIL ==================
      For i = 1 To mCArray_Detail.ItemCount
         EQTypeCode = Trim$((mCArray_Detail(i, detail.EQ_Code)))
         RentGroupCode = Trim$((mCArray_Detail(i, detail.Rent_Code)))
         InsurPriceCode = Trim$((mCArray_Detail(i, detail.Insur_Code)))
      
         Select Case Trim$((mCArray_Detail(i, detail.Insur_Type)))
            Case modConstants.INSUR_LAW_PRICE_NAME: InsurType = modConstants.INSUR_LAW_PRICE_CODE
            Case modConstants.INSUR_CLS1_PRICE_NAME: InsurType = modConstants.INSUR_CLS1_PRICE_CODE
            Case modConstants.INSUR_CLS2_PRICE_NAME: InsurType = modConstants.INSUR_CLS2_PRICE_CODE
            Case modConstants.INSUR_CLS3_PRICE_NAME: InsurType = modConstants.INSUR_CLS3_PRICE_CODE
            Case modConstants.INSUR_CLS3_PRICE_PLUS_NAME: InsurType = modConstants.INSUR_CLS3_PRICE_PLUS_CODE
         End Select
      
'         Price = Format_Number(Trim$(mCArray_Detail(i, detail.Insur_Price)), 2, False)
         
         Price = mCArray_Detail(i, detail.Insur_Price)
         Price = CDbl_EX(Price)
         
         Qty = Trim$((mCArray_Detail(i, detail.Quantity)))
         unit = Trim$((mCArray_Detail(i, detail.Unit_Name)))
      
         If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_TYPE_CODE", EQTypeCode, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_GROUP_CODE", RentGroupCode, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_PRICE_CODE", InsurPriceCode, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_TYPE", InsurType, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_PRICE", Price, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "QUANTITY", Qty, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_NAME", unit, i - 1) Then GoTo BEFORE_EXIT
         
         insurCount = mCArray_Detail(i, detail.Insur_count)
         Set TmpCol = mColInsur(i)
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSURE_COUNT", insurCount, i - 1) Then GoTo BEFORE_EXIT
         For j = 1 To insurCount
            ReDim sData(COL_INSUR.count) As String
            sData = TmpCol(j)
            If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_NO[" & i - 1 & "]", sData(COL_INSUR.Insur_NO), j - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID[" & i - 1 & "]", sData(COL_INSUR.DOH_ID), j - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_EQ_FILE_ID[" & i - 1 & "]", sData(COL_INSUR.INSUR_EQ_FILE_ID), j - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_SEND_ID[" & i - 1 & "]", sData(COL_INSUR.Insur_Send_ID), j - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_EFF_DATE[" & i - 1 & "]", sData(COL_INSUR.INSUR_EFF_DATE), j - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_EXP_DATE[" & i - 1 & "]", sData(COL_INSUR.INSUR_EXP_DATE), j - 1) Then GoTo BEFORE_EXIT
         Next j
         
         
      Next i

      If iMode = Add Then
         If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
         If Not modUtil.CallService(gSaSc, "E1_InsInsurPurchase", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      Else: iMode = edit

      
         If Not SASDAddVar(gSaSc, pSASD, "INSUR_PURC_ID", mCArray_Header(1, Header.INSUR_PURC_ID)) Then GoTo BEFORE_EXIT
         If Not modUtil.CallService(gSaSc, "E1_UpdInsurPurchase", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
      End If
      
   End If
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim INSUR_PURC_ID As String
   Dim Status As String
   Dim Insur_Purc_D_ID As String
   Dim i As Long
   
   DeleteData = False
   INSUR_PURC_ID = Trim$(mCArray_Header(1, Header.INSUR_PURC_ID))
   Status = Trim$(mCArray_Header(1, Header.Upd_Equip_Status))
   
   pSASD = gSaSc.SASDAlloc


   '================== HEADER ==================
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_PURC_ID", INSUR_PURC_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", mCArray_Detail.ItemCount) Then GoTo BEFORE_EXIT

   '================== DETAIL ==================
   For i = 1 To mCArray_Detail.ItemCount
      Insur_Purc_D_ID = Trim$((mCArray_Detail(i, detail.Insur_Purc_D_ID)))
      If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_PURC_D_ID", Insur_Purc_D_ID, i) Then GoTo BEFORE_EXIT
   Next i

   If Not modUtil.CallService(gSaSc, "E1_DelInsurPurchase", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
Dim mclsArray As clsReport
Dim sCoh_no As String
Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF168
   Set mclsArray.VSPrinter = frmPreview.mSVSP
'   Set mclsArray.clsReport_CGridArrayHeader = mCArray_Header
'   Set mclsArray.clsReport_CGridArray = mCArray_Detail
   If Not mclsArray.Previews(Errcode) Then GoTo BEFORE_EXIT
   
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frmPreview Is Nothing Then mLock.UnlockUI
   If Not mclsArray Is Nothing Then mLock.UnlockUI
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

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray_Header = New CgrdArray
   Set mCArray_Detail = New CgrdArray
   Set mCArray_InsurPrice = New CgrdArray
   
   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDoc_NO.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdConfirm.tag = "ADJUST"
   cmdCancelInsurPurchase.tag = "CANCEL_ADJUST"
   cmdAddInsur_NO.tag = "UPLOAD"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadDataInsurType
   Call LoadDataInsurPrice
   Call LoadCboInsurType
   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   iMode = Initial
   iModeDetail = Initial
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   
   Call SetControl(False)
   Call SetControlDetail(False)
   
   txtDoc_NO.Locked = False
   
   cmdConfirm.Visible = False
   cmdCancelInsurPurchase.Visible = False
   lblUpdEquipStatus.Caption = ""
   cmdAddInsur_NO.enabled = False
   FlagApprInsurPurchase = False
   Appr = False
   Cancel = False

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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray_Header = Nothing
   Set mCArray_Detail = Nothing
   Set mCArray_InsurPrice = Nothing
   Set frmEMSS168 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   
   Call SetFocusGrid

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

Private Sub cboInsurType_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not InitCboInsurPrice Then GoTo BEFORE_EXIT
   
   If cboInsurType.listindex <> -1 And cboInsurPrice.listindex <> -1 Then
      If Not LoadDataPrice Then GoTo BEFORE_EXIT
      txtPrice.Text = Price
   Else
      txtPrice.Text = ""
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboInsurType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboInsurPrice_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboInsurType.listindex <> -1 And cboInsurPrice.listindex <> -1 Then
      If Not LoadDataPrice Then GoTo BEFORE_EXIT
      txtPrice.Text = Format_Number(Trim$(Price), 2, True)
   Else
      txtPrice.Text = ""
   End If
   
   If txtQty.Text <> "" And txtPrice.Text <> "" Then
      txtPrice.Text = Format_Number(Trim$(txtPrice.Text), 2, True)
      txtSum.Text = Format_Number((val(Format_Number(Trim$(txtPrice.Text), 2, False)) * val(Trim$(txtQty.Text))), 2, True)
   Else
      txtSum.Text = ""
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboInsurPrice_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_Change()
On Error GoTo ErrHandle
   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call ClearDetailField
   Call ClearFieldN_Non_Header
   Call ClearGrid
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtCompanyCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not LoadDataCompany Then
         mLock.UnlockUI: If txtCompanyCode.enabled Then txtCompanyCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      txtCompanyName.Text = CompanyName
   Else
      txtCompanyName.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCompanyCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function FillHeader() As Boolean
On Error GoTo ErrHandle

   txtDoc_NO.Text = mCArray_Header.data(1, Header.doc_no)
   If mCArray_Header.data(1, Header.DOC_DATE) <> "" Then mskDate(0).Text = mCArray_Header.data(1, Header.DOC_DATE)
   
   txtCompanyCode.Text = mCArray_Header.data(1, Header.INSUR_COP_CODE)
   txtCompanyName.Text = mCArray_Header.data(1, Header.Insur_Cop_Name)
   txtRemark.Text = mCArray_Header.data(1, Header.Remark)
   If mCArray_Header.data(1, Header.EFF_DATE) <> "" Then mskDate(1).Text = mCArray_Header.data(1, Header.EFF_DATE)
   If mCArray_Header.data(1, Header.Exp_Date) <> "" Then mskDate(2).Text = mCArray_Header.data(1, Header.Exp_Date)
   mSTATUS = mCArray_Header.data(1, Header.Upd_Equip_Status)
   If mCArray_Header.data(1, Header.Upd_Equip_Status) = modConstants.UPD_EQUIP_STATUS_NON_CODE Then
      lblUpdEquipStatus.Caption = "สถานะ : " & modConstants.UPD_EQUIP_STATUS_NON_NAME
      cmdConfirm.Visible = cBoolTag(cmdConfirm.tag) And iMode = Ready
      cmdCancelInsurPurchase.Visible = False
   ElseIf mCArray_Header.data(1, Header.Upd_Equip_Status) = modConstants.UPD_EQUIP_STATUS_APP_CODE Then
      lblUpdEquipStatus.Caption = "สถานะ : " & modConstants.UPD_EQUIP_STATUS_APP_NAME
      cmdConfirm.Visible = False
      cmdCancelInsurPurchase.Visible = cBoolTag(cmdCancelInsurPurchase.tag) And iMode = Ready
      cmdAddInsur_NO.enabled = False
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   Else
      lblUpdEquipStatus.Caption = ""
      cmdConfirm.Visible = False
      cmdCancelInsurPurchase.Visible = False
   End If
   txtCreateUser.Text = mCArray_Header.data(1, Header.Create_User)
   txtCreateDate.Text = mCArray_Header.data(1, Header.CREATE_DATETIME)
   txtUpdateUser.Text = mCArray_Header.data(1, Header.Update_User)
   txtUpdateDate.Text = mCArray_Header.data(1, Header.CREATE_DATETIME)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillHeader")
   Err.Raise gErrhandler.LastErrNo, "FillHeader", gErrhandler.LastErrMsg
End Function
Private Sub txtDoc_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   Set mCArray_Header = New CgrdArray
      
   'If mOldDocNo = Trim$(txtDoc_NO.Text) Then GoTo BEFORE_EXIT
   If Not LoadDataInsurPurchase Then
      mLock.UnlockUI: If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mCArray_Header.ItemCount > 0 Then
      iMode = Ready
      iModeDetail = Initial
      Call SetMode(Me, iMode)
      Call SetModeDetail(iModeDetail)
      Call SetControl(False)
      Call SetControlDetail(False)
      Call SetFocusGrid
      Call FillHeader
      Call chkStatus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_NO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEquipCode_Change()
On Error GoTo ErrHandle
   txtEquipName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEquipCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEquipCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim Name As String
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call LoadData_Engid(Trim$(txtEquipCode.Text), Name, "")
    txtEquipName.Text = Name
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEquipCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub CalculateSumm()
On Error GoTo ErrHandle
   txtSum.Text = Format_Number(UnFormat_Number(txtPrice.Text) * UnFormat_Number(txtQty.Text))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateSumm")
   Err.Raise gErrhandler.LastErrNo, "CalculateSumm", gErrhandler.LastErrMsg
End Sub

Private Sub txtPrice_Change()
On Error GoTo ErrHandle
   
   Call CalculateSumm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   Call CalculateSumm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQty_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Call CalculateSumm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQty_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Name As String

   If KeyCode = vbKeyReturn Then
      If txtEquipName.Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEquip, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtRentGroupCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataRent_id(txtEquipCode.Text, txtRentGroupCode.Text, lblRentGroup.Caption, Name) Then
         mLock.UnlockUI: If txtRentGroupCode.enabled Then txtRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      txtRentGroupName.Text = Name
   Else
      txtRentGroupName.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_LostFocus()
On Error GoTo ErrHandle

   If txtQty.Text <> "" And txtPrice.Text <> "" Then
      txtSum.Text = CDbl_EX(Trim$(txtPrice.Text)) * CDbl_EX(Trim$(txtQty.Text))
   Else
      txtSum.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQty_LostFocus()
On Error GoTo ErrHandle

   If txtQty.Text <> "" And txtPrice.Text <> "" Then
      txtSum.Text = CDbl_EX(Trim$(txtPrice.Text)) * CDbl_EX(Trim$(txtQty.Text))
   Else
      txtSum.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQty_LostFocus")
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

   Call ClickCalendar(mskDate(Index))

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

Private Sub cmdCancelList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeDetail = Ready
   Call ClearDetailField
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(True)
   Call SetFocusGrid

   mLock.UnlockUI
   
   cmdSave.enabled = True
   cmdCancel.enabled = True
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeDetail = Add
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(True)
   Call ClearDetailField
   
   
   mLock.UnlockUI
   txtEquipCode.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MyCmdSaveList_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not MyCmdSaveList_Click Then GoTo BEFORE_EXIT
   Call ClearDetailField
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyCmdSaveList_Click() As Boolean
On Error GoTo ErrHandle
MyCmdSaveList_Click = False
   If Not ValidateDataDetail Then GoTo BEFORE_EXIT
   Dim sInsur(COL_INSUR.count) As String
   Dim TmpCol As Collection
   Dim DetailData(CONST_COL_COUNT_DETAIL) As String
   Dim i As Long
   
   If grdData.ItemCount = 0 Then
      DetailData(detail.ORDER_NO) = 1
      txtTotal.Text = "0"
   Else
      DetailData(detail.ORDER_NO) = grdData.ItemCount + 1
   End If

   DetailData(detail.EQ_Code) = Trim$(txtEquipCode.Text)
   DetailData(detail.EQ_Name) = Trim$(txtEquipName.Text)
   DetailData(detail.Rent_Code) = Trim$(txtRentGroupCode.Text)
   DetailData(detail.Rent_name) = Trim$(txtRentGroupName.Text)
   
   If cboInsurType.Text = modConstants.INSUR_LAW_PRICE_NAME Then
      DetailData(detail.Insur_Price_Code) = mCboInsurLawType(GetListIndexByText(cboInsurPrice) + 1, CONST_FULLNAME)
'      DetailData(detail.Insur_Price_Code) = mCboInsurLawType(cboInsurPrice.listindex + 1, CONST_FULLNAME)
      DetailData(detail.Insur_Code) = mCboInsurLawType(GetListIndexByText(cboInsurPrice) + 1, CONST_INSUR_CODE)
   Else
      DetailData(detail.Insur_Price_Code) = mCboInsurClsType(GetListIndexByText(cboInsurPrice) + 1, CONST_FULLNAME)
'      DetailData(detail.Insur_Price_Code) = mCboInsurClsType(cboInsurPrice.listindex + 1, CONST_FULLNAME)
      DetailData(detail.Insur_Code) = mCboInsurClsType(GetListIndexByText(cboInsurPrice) + 1, CONST_INSUR_CODE)
   End If
   
   Select Case GetListIndexByText(cboInsurType)
      Case 0: DetailData(detail.Insur_Type) = modConstants.INSUR_LAW_PRICE_NAME
      Case 1: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS1_PRICE_NAME
      Case 2: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS2_PRICE_NAME
      Case 3: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS3_PRICE_NAME
      Case 4: DetailData(detail.Insur_Type) = modConstants.INSUR_CLS3_PRICE_PLUS_NAME
   End Select

   DetailData(detail.Insur_Price) = Trim$(txtPrice.Text)
   DetailData(detail.Quantity) = Trim$(txtQty.Text)
   DetailData(detail.Unit_Name) = Trim$(txtUnit.Text)
   DetailData(detail.TOTAL_PRICE) = Format_Number(Trim$(txtSum.Text), 2, True)
   DetailData(detail.Insur_EQ_Cnt) = val(txtShowCount.Text)
   txtTotal.Text = Format_Number( _
                   CDbl(Format_Number(txtTotal.Text, , False)) + _
                   CDbl(Format_Number(DetailData(detail.TOTAL_PRICE), , False)) - _
                   CDbl(Format_Number(mCArray_Detail(grdData.row, detail.TOTAL_PRICE), , False)) _
                   , 2, True)

   If iModeDetail = Add Then
      DetailData(detail.Insur_count) = 0
      mCArray_Detail.Add DetailData
      Set TmpCol = New Collection
      TmpCol.Add sInsur
      If mColInsur Is Nothing Then Set mColInsur = New Collection
      mColInsur.Add TmpCol
   Else: iModeDetail = edit

      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.EQ_Code) = DetailData(detail.EQ_Code)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.EQ_Name) = DetailData(detail.EQ_Name)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Rent_Code) = DetailData(detail.Rent_Code)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Rent_name) = DetailData(detail.Rent_name)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Price_Code) = DetailData(detail.Insur_Price_Code)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Code) = DetailData(detail.Insur_Code)

      Select Case cboInsurType.listindex
         Case 0: mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Type) = DetailData(detail.Insur_Type)
         Case 1: mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Type) = DetailData(detail.Insur_Type)
         Case 2: mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Type) = DetailData(detail.Insur_Type)
         Case 3: mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Type) = DetailData(detail.Insur_Type)
         Case 4: mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Type) = DetailData(detail.Insur_Type)
      End Select

      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Insur_Price) = DetailData(detail.Insur_Price)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Quantity) = DetailData(detail.Quantity)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.Unit_Name) = DetailData(detail.Unit_Name)
      mCArray_Detail.data(grdData.RowIndex(grdData.row), detail.TOTAL_PRICE) = DetailData(detail.TOTAL_PRICE)
  End If
   
   Dim tmpRow As Long
   tmpRow = grdData.row
   mCGridEx.Rebind
   grdData.row = tmpRow
MyCmdSaveList_Click = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdSaveList_Click")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   Dim i As Long
   Dim tmpRow As Long
   sRow = grdData.row
   
   txtTotal.Text = Format_Number(CDbl(txtTotal.Text) - CDbl(mCArray_Detail(sRow, detail.TOTAL_PRICE)))
   If val(txtTotal.Text) = 0 Then txtTotal.Text = ""


   tmpRow = grdData.row
   Call mCArray_Detail.Remove(grdData.row)
   Call mColInsur.Remove(tmpRow)
   
   For i = 1 To mCArray_Detail.ItemCount
      mCArray_Detail(i, detail.ORDER_NO) = i
   Next i
   mCGridEx.Rebind
   If tmpRow >= mCArray_Detail.ItemCount Then tmpRow = mCArray_Detail.ItemCount
   grdData.row = tmpRow
   
   If mCArray_Detail.ItemCount <= 0 Then
      cmdDeleteList.enabled = False
      cmdEditList.enabled = False
      Call ClearDetailField
      cmdAddInsur_NO.enabled = False
   End If

   Call grdData_RowColChange(grdData.row, 1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= CONTROL BUTTON ================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      txtTotal.Text = "0"
      mCArray_Detail.Clear
      mCGridEx.Rebind
      iMode = Initial
      iModeDetail = Initial
      Call SetMode(Me, iMode)
      Call SetModeDetail(iModeDetail)
      Call SetControl(False)
      Call SetControlDetail(False)
      Call ClearField
   ElseIf iMode = edit Then
      txtDoc_NO.Text = mOldDocNo
      If Not LoadDataInsurPurchase Then GoTo BEFORE_EXIT
      iMode = Ready
      iModeDetail = Initial
      Call SetMode(Me, iMode)
      Call SetModeDetail(iModeDetail)
      Call SetControl(False)
      Call SetControlDetail(False)
      Call SetFocusGrid
      cmdAddInsur_NO.enabled = True
   End If
   
   cmdDoc_NO.enabled = cBoolTag(cmdDoc_NO.tag)
   mLock.UnlockUI
   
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
Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS170
   Set frm = New frmEMSS170
   
   Load frm
   frm.Show vbModal
   
   If frm.InsurPurchaseID = "" Then GoTo BEFORE_EXIT
   
   txtDoc_NO.Text = frm.DocNO
   
   If Not LoadDataInsurPurchase Then GoTo BEFORE_EXIT
   
   iMode = Ready
   iModeDetail = Initial
      
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControl(False)
   Call SetControlDetail(False)
   Call SetFocusGrid
   Call chkStatus
   

   cmdDoc_NO.enabled = cBoolTag(cmdDoc_NO.tag)
   FlagApprInsurPurchase = False
   Appr = False
   Cancel = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   iModeDetail = Ready
   txtTotal.Text = "0"
   mCArray_Header.Clear
   mCArray_Detail.Clear
   
   Call ClearField
   Call ClearDetailField
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControl(True)
   Call SetControlDetail(False)
   cmdDoc_NO.enabled = False
   mCGridEx.Rebind
   
   cmdConfirm.Visible = False
   cmdCancelInsurPurchase.Visible = False
      
   txtDoc_NO.Locked = False
   FlagApprInsurPurchase = False
   Appr = False
   Cancel = False
   
   mLock.UnlockUI
   txtDoc_NO.SetFocus
   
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

   iMode = edit
   iModeDetail = Ready
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(True)
   
   mskDate(0).enabled = False
   cmdDate(0).enabled = False
   grdData.enabled = True
   txtDoc_NO.Locked = False
   cmdDoc_NO.enabled = False
   cmdConfirm.Visible = False
   cmdCancelInsurPurchase.Visible = False

   FlagApprInsurPurchase = False
   Appr = False
   Cancel = False
   
   Call SetFocusGrid
   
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

   Screen.MousePointer = vbHourglass

   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadDataInsurPurchase
   Call chkStatus
   
   iMode = Ready
   iModeDetail = Initial
   
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(False)
  
   txtDoc_NO.Locked = False
   txtDoc_NO.enabled = True
   
   FlagApprInsurPurchase = False
   Appr = False
   Cancel = False
   
   mLock.UnlockUI
   Screen.MousePointer = vbDefault
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT

   iMode = Initial
   iModeDetail = Initial
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(False)
   Call ClearDetailField
   Call ClearField
   Call ClearGrid
   
   cmdConfirm.Visible = False
   cmdCancel.Visible = False
   
   txtDoc_NO.Locked = False
   
   FlagApprInsurPurchase = False
   Appr = False
   Cancel = False
   
   Screen.MousePointer = vbDefault
   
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

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   FlagApprInsurPurchase = True
   Appr = True
   Cancel = False
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not ValidateData_Ingrid Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
      
   Call LoadDataInsurPurchase
   Call SetFocusGrid
   Call SetControl(False)
   Call SetControlDetail(False)
   Call chkStatus
   
   txtDoc_NO.Locked = False
   txtDoc_NO.enabled = True
   
   cmdEdit.enabled = False
   cmdDelete.enabled = False
   cmdConfirm.Visible = False
   cmdCancelInsurPurchase.Visible = True
   
   mLock.UnlockUI
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelInsurPurchase_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   FlagApprInsurPurchase = True
   Appr = False
   Cancel = True
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not ValidateData_Ingrid Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
      
   Call LoadDataInsurPurchase
   Call SetFocusGrid
   Call SetControl(False)
   Call SetControlDetail(False)
   Call chkStatus
   iMode = Ready
   iModeDetail = Initial
         
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
               
   txtDoc_NO.Locked = False
   txtDoc_NO.enabled = True
   
   cmdCancelInsurPurchase.Visible = False
   
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelInsurPurchase_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== LOOKUP =====================================

Private Sub cmdDoc_NO_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   

   Call SearchClick
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_NO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCompany_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As FrmEMSS190
   Set frm = New FrmEMSS190
   
   Load frm
   frm.Show vbModal
   
   txtCompanyCode.Text = frm.CompanyCode
   txtCompanyName.Text = frm.CompanyName

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPosition_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEquip_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   
   Load frm
   frm.Show vbModal
   
   txtEquipCode.Text = frm.gId
   txtEquipName.Text = frm.gDesc
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS228

   If txtEquipName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEquip, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmEMSS228

   frm.EQ_TYPE_CODE = Trim$(txtEquipCode.Text)
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentGroupCode.Text = frm.RENT_GROUP_CODE
         txtRentGroupName.Text = frm.RENT_GROUP_NAME
      End If
   End If
   
   mLock.UnlockUI: If txtRentGroupCode.enabled Then txtRentGroupCode.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddInsur_NO_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim tmpMode As Enum_ScrMode
   Dim frm As frmEMSS169
   Set frm = New frmEMSS169
   
   If mCArray_Detail.ItemCount > 0 Then
      frm.EQ_Code = mCArray_Detail(grdData.row, detail.EQ_Code)
      frm.EQ_Name = mCArray_Detail(grdData.row, detail.EQ_Name)
      frm.RentGroup_Code = mCArray_Detail(grdData.row, detail.Rent_Code)
      frm.RentGroup_Name = mCArray_Detail(grdData.row, detail.Rent_name)
      frm.Quantity = mCArray_Detail(grdData.row, detail.Quantity)
      frm.INSUR_PURC_ID = mCArray_Header(1, Header.INSUR_PURC_ID)
      frm.Insur_Purc_D_ID = mCArray_Detail(grdData.row, detail.Insur_Purc_D_ID)
      frm.EFF_DATE = mCArray_Header(1, Header.EFF_DATE)
      frm.Exp_Date = mCArray_Header(1, Header.Exp_Date)
      frm.Upd_Equip_Status = mCArray_Header(1, Header.Upd_Equip_Status)
      frm.Insur_Type = mCArray_Detail(grdData.row, detail.Insur_Type)
      frm.Insur_EQ_Cnt = mCArray_Detail(grdData.row, detail.Insur_EQ_Cnt)
   End If
   
   Load frm
   frm.Show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   txtShowCount.Text = frm.Qty_Insur_NO
   tmpMode = iMode
   Call LoadDataInsurPurchase
   If tmpMode = edit Then
      iMode = tmpMode
      Call SetMode(Me, iMode)
      Call SetModeDetail(Ready)
      cmdConfirm.Visible = False
      cmdAddInsur_NO.enabled = True
   End If
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddInsur_NO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ClearGrid() As Boolean
On Error GoTo ErrHandle
   
   If mCArray_Detail.ItemCount <= 0 Then GoTo BEFORE_EXIT
   txtTotal.Text = "0"
   mCArray_Detail.Clear
   mCGridEx.Rebind
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function chkStatus()
On Error GoTo ErrHandle
   
   If mSTATUS = modConstants.UPD_EQUIP_STATUS_APP_CODE Then
      cmdAddInsur_NO.enabled = True
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   ElseIf mSTATUS = modConstants.UPD_EQUIP_STATUS_NON_CODE Then
      cmdAddInsur_NO.enabled = True
      cmdEdit.enabled = True
      cmdDelete.enabled = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Function
