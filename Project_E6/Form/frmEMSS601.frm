VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS601 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7320
   ClientLeft      =   120
   ClientTop       =   2130
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   ScaleHeight     =   7320
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSearchF104 
      Caption         =   "ค้นหา พ.1-04"
      Height          =   375
      Left            =   7800
      TabIndex        =   16
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelStatus 
      Caption         =   "ยกเลิกเอกสาร"
      Height          =   375
      Left            =   6300
      TabIndex        =   73
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1260
      TabIndex        =   12
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2520
      TabIndex        =   13
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9105
      TabIndex        =   17
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3765
      TabIndex        =   14
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5040
      TabIndex        =   15
      Top             =   6690
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การเบิกของข้ามศูนย์เครื่องจักรกล (พ. 20)"
      Height          =   6675
      Left            =   0
      TabIndex        =   28
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   2325
         Left            =   60
         TabIndex        =   41
         Top             =   -30
         Width           =   11535
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จัดซื้อ/จัดจ้าง"
            Height          =   735
            Left            =   6945
            TabIndex        =   69
            Top             =   240
            Width           =   4425
            Begin VB.ComboBox cboType 
               BackColor       =   &H00FFFFFF&
               Height          =   315
               Left            =   1470
               Style           =   2  'Dropdown List
               TabIndex        =   70
               Top             =   225
               Width           =   2910
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทการขอ"
               Height          =   315
               Left            =   210
               TabIndex        =   71
               Top             =   270
               Width           =   1125
            End
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3375
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   330
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2250
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   5625
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1500
            Width           =   330
         End
         Begin EMS.SmartTextBox txtReason 
            Height          =   315
            Left            =   1110
            TabIndex        =   4
            Top             =   1890
            Width           =   4830
            _ExtentX        =   8520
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
         Begin EMS.SmartTextBox txtF104_no 
            Height          =   315
            Left            =   4965
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   330
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtF020_no 
            Height          =   315
            Left            =   1110
            TabIndex        =   0
            Top             =   330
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
         Begin EMS.SmartTextBox txtF26_no 
            Height          =   315
            Left            =   4950
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   1110
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtF28_no 
            Height          =   315
            Left            =   4950
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   720
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtInform 
            Height          =   315
            Left            =   1110
            TabIndex        =   3
            Top             =   1500
            Width           =   2235
            _ExtentX        =   3942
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
         Begin EMS.SmartTextBox txtPart_type 
            Height          =   315
            Left            =   1110
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   1110
            Width           =   2235
            _ExtentX        =   3942
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtTo_org_name 
            Height          =   315
            Left            =   5985
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   1500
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1110
            TabIndex        =   1
            Top             =   720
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
            Left            =   8595
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   1110
            Width           =   2775
            _ExtentX        =   4895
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
         Begin EMS.SmartTextBox txtTambon 
            Height          =   315
            Left            =   6465
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1890
            Width           =   2760
            _ExtentX        =   4868
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtFrom1 
            Height          =   315
            Left            =   8595
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   1500
            Width           =   2775
            _ExtentX        =   4895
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
         Begin EMS.SmartTextBox txtProvince 
            Height          =   315
            Left            =   9990
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   1875
            Width           =   1380
            _ExtentX        =   2434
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
         Begin MSMask.MaskEdBox txtTo_org_id 
            Height          =   315
            Left            =   4950
            TabIndex        =   5
            Top             =   1500
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จังหวัด"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   9240
            TabIndex        =   65
            Top             =   1950
            Width           =   615
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำบล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5940
            TabIndex        =   64
            Top             =   1920
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            Height          =   255
            Left            =   8070
            TabIndex        =   63
            Top             =   1170
            Width           =   375
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ใบเบิกเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   90
            TabIndex        =   50
            Top             =   330
            Width           =   975
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   510
            TabIndex        =   49
            Top             =   720
            Width           =   495
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทสิ่งของ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   90
            TabIndex        =   48
            Top             =   1110
            Width           =   975
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึง"
            Height          =   255
            Left            =   4410
            TabIndex        =   47
            Top             =   330
            Width           =   495
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เพื่อใช้"
            Height          =   255
            Left            =   90
            TabIndex        =   46
            Top             =   1890
            Width           =   975
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ใบสั่งจ่ายจากคลังเลขที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3210
            TabIndex        =   45
            Top             =   1110
            Width           =   1695
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ใบสั่งซื้อเลขที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3210
            TabIndex        =   44
            Top             =   720
            Width           =   1695
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติจัดหา"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   90
            TabIndex        =   43
            Top             =   1500
            Width           =   975
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯผู้จัดหา"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   3300
            TabIndex        =   42
            Top             =   1500
            Width           =   1545
         End
      End
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9735
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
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
         Left            =   6285
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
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
         Left            =   3645
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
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
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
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
         Caption         =   "รายการเบิก"
         Height          =   3900
         Left            =   60
         TabIndex        =   29
         Top             =   2340
         Width           =   11535
         Begin VB.CommandButton cmdEdit_List 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10005
            TabIndex        =   10
            Top             =   3105
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtPart_name 
            Height          =   315
            Left            =   2880
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   3120
            Width           =   1800
            _ExtentX        =   3175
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   5220
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   3120
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtPart_code 
            Height          =   315
            Left            =   1050
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   3120
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtPrice_eva 
            Height          =   315
            Left            =   7575
            TabIndex        =   8
            Top             =   3105
            Width           =   1020
            _ExtentX        =   1799
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   30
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
            Left            =   8625
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   3105
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
            MaxLength       =   30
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
            Left            =   7575
            TabIndex        =   9
            Top             =   3465
            Width           =   1020
            _ExtentX        =   1799
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
            Left            =   8625
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   3465
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
            MaxLength       =   30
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
            TabIndex        =   7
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
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS601.frx":0000
            FormatStyle(2)  =   "frmEMSS601.frx":015C
            FormatStyle(3)  =   "frmEMSS601.frx":020C
            FormatStyle(4)  =   "frmEMSS601.frx":02C0
            FormatStyle(5)  =   "frmEMSS601.frx":0398
            FormatStyle(6)  =   "frmEMSS601.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS601.frx":0530
         End
         Begin EMS.SmartTextBox txtSumPrice_eva 
            Height          =   315
            Left            =   7410
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   2685
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtSumPrice 
            Height          =   315
            Left            =   10005
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2685
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   60
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtMake_name 
            Height          =   315
            Left            =   1635
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   2745
            Width           =   3045
            _ExtentX        =   5371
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
         Begin EMS.SmartTextBox txtMake_code 
            Height          =   315
            Left            =   1050
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   2745
            Width           =   540
            _ExtentX        =   953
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
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   405
            TabIndex        =   68
            Top             =   2775
            Width           =   615
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   75
            TabIndex        =   40
            Top             =   3150
            Width           =   960
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4680
            TabIndex        =   39
            Top             =   3120
            Width           =   510
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาประมาณ หน่วยละ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5970
            TabIndex        =   38
            Top             =   3120
            Width           =   1575
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาจริง หน่วยละ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6090
            TabIndex        =   37
            Top             =   3465
            Width           =   1455
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาประมาณ "
            Height          =   255
            Left            =   6090
            TabIndex        =   36
            Top             =   2685
            Width           =   1335
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาจริง"
            Height          =   255
            Left            =   8910
            TabIndex        =   35
            Top             =   2685
            Width           =   1035
         End
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5565
         TabIndex        =   59
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8730
         TabIndex        =   58
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2910
         TabIndex        =   57
         Top             =   6300
         Width           =   735
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   56
         Top             =   6300
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10470
      TabIndex        =   22
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10470
      TabIndex        =   18
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton cmdUndoCancel 
      Caption         =   "Undo ยกเลิกเอกสาร"
      Height          =   375
      Left            =   6300
      TabIndex        =   74
      Top             =   6690
      Width           =   1785
   End
End
Attribute VB_Name = "frmEMSS601"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS601"
Private Const FORM_TITLE = "การเบิกของข้ามศูนย์เครื่องจักรกล (พ. 20)"
Private Const SCREEN_ID = "EMSS601"
Private mSCREEN_NO As String

Public mLogin As Boolean
Private mLock As clsLockUI
Dim mCArray As CgrdArray
Dim mCArrayOrg As CgrdArray
Dim mCGridEx As CGridEX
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
   Tot_price As String
   To_org_id As String
   
End Type
Private mStack As TypeInput_Stack

Private mServiceName As String
Private mEF020_no As String
Private mTot_quotation_price As String
Private mTot_price As String

Private Const CONST_ORG_COUNT = 8
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_ORG_CENTER = 3
Private Const CONST_ORG_TASK = 4
Private Const CONST_ORG_LEVEL = 5
Private Const CONST_STATUS = 6
Private Const CONST_ORG_ID_PARENT = 7

Private Const CONST_COL_COUNT = 21
Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_NAME = 2
Private Const CONST_MAKE_CODE = 3
Private Const CONST_PART_CODE = 4
Private Const CONST_PART_NAME = 5
Private Const CONST_QUOTATION_PRICE = 6
Private Const CONST_TOT_QUOTATION_PRICE = 7
Private Const CONST_PRICE = 8
Private Const CONST_TOT_PRICE = 9
Private Const CONST_F020_ID = 10
Private Const CONST_PART_ID = 11
Private Const CONST_MAKE_ID = 12
Private Const CONST_MAKE_NAME = 13
Private Const CONST_UNIT_ID = 14
Private Const CONST_UNIT_CODE = 15
Private Const CONST_F104_ID = 16
Private Const CONST_PART_TYPE_ID = 17
Private Const CONST_PART_TYPE_CODE = 18
Private Const CONST_PART_TYPE_NAME = 19
Private Const CONST_UNIT_SHORT_NAME = 20

Private Check_org As Boolean
Private Check_org_status As Boolean
Private sCode As String
Private blnLoadLstF104_D As Boolean

Private mOld_Doc_no As String
Private mDOC_STATUS As String
Private mStatus As String


Public Property Let pIn_Out(pData As String)
   mIn_Out = pData
End Property

Private Sub cmdCancelStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim errCode As Long
   If MsgBox(GetMsg(Confirmation, "ยกเลิกเอกสาร พ. 20 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Cancel_F020("1") Then GoTo BEFORE_EXIT
   If Not Loaddata(errCode, sCode) Then
      mScreenMasterMode.Mode = Initial
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call chkStatus
      txtF020_no.Locked = False
      txtF020_no.SetFocus
      mOld_Doc_no = ""
      GoTo BEFORE_EXIT
   End If

   mOld_Doc_no = Trim$(txtF020_no.Text)
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate())
   mLock.UnlockUI
   mskDate.SetFocus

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
   If Not mLock.lockUI Then
      Exit Sub
   End If
If MsgBox(GetMsg(Delete_Data_Confirm, "เอกสาร พ. 20 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMasterMode.Mode = Initial
Call SetMode(Me, mScreenMasterMode.Mode)
Call SetButton_UI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.DataClear
Call mCGridEx.Rebind
txtF020_no.Text = ""
mLock.UnlockUI
If txtF020_no.Enabled Then txtF020_no.SetFocus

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

Private Sub cmdEdit_list_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Not Validate_DataDetail Then GoTo BEFORE_EXIT
If mScreenDetailMode.Mode = Add Then
   Call EditData
   GoTo BEFORE_EXIT
End If

Call EditData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_list_Click")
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
   
   Me.Hide
   Unload Me
   frmMain.lblScreenName.Caption = ("เมนูหลัก")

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim mclsArray As ClsReport
Dim errCode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF605
   
   Set mclsArray.VSPrinter = frmPreview.mSVSP


   Call mclsArray.AddParam(txtF020_no.Text, "F020_NO")
   Call mclsArray.AddParam(gCurrBudgetType, "BUDGET_TYPE")
   Call mclsArray.AddParam(gUser.Org_ID, "ORG_ID")
   
'############# Preview Report ################
   If Not mclsArray.Previews(errCode) Then GoTo BEFORE_EXIT
   
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdPrint_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
If Not mLock.lockUI Then
   Exit Sub
End If

   Call ShowPopUp020
   mLock.UnlockUI
   txtF020_no.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearchF104_Click()
On Error GoTo ErrHandle
If Not mLock.lockUI Then
   Exit Sub
End If

   ShowPopUp104
   mLock.UnlockUI
   txtF020_no.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF104_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUndoCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim errCode As Long
   
   If MsgBox(GetMsg(Confirmation, "Undo ยกเลิกเอกสาร พ. 20 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Cancel_F020("2") Then GoTo BEFORE_EXIT
   If Not Loaddata(errCode, sCode) Then
      mScreenMasterMode.Mode = Initial
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call chkStatus
      txtF020_no.Locked = False
      txtF020_no.SetFocus
      mOld_Doc_no = ""
      GoTo BEFORE_EXIT
   End If

   mOld_Doc_no = Trim$(txtF020_no.Text)
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUndoCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView_Click(Index As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then
   Exit Sub
End If

   Select Case Index
      Case 0
         Call ShowPopUp020
         mLock.UnlockUI
         txtF020_no.SetFocus
      Case 1
         'txtTo_org_name.Text = ""
         Call ShowPopUpOgr
         mLock.UnlockUI
         If txtTo_org_id.Enabled Then txtTo_org_id.SetFocus
   End Select
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
'   frmMainMenu.Hide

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
Dim obj As control

   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdView(0).tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdCancelStatus.tag = "CANCEL"
   cmdUndoCancel.tag = "UNDO_CANCEL"

   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   mScreenMasterMode.Mode = Initial
   Call InitForm_Style(Me, True, True, True)
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call AddItem 'รอดูว่าเรียก  Service
   cboType.listindex = 0
   mskDate.Text = gConstMskDate
   txtTo_org_id.Mask = gConstOrg
  
   Call ClearField(0)
   Call InitGrid
   
   mOld_Doc_no = ""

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_GXColumns() As GXColumn
Dim m_ColCount As Long
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)

'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter) 'PART_ORDER
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประมาณ", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประมาณ(รวม)", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจริง", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจริง(รวม)", 2, jgexAlignRight)
m_TotalWidth = 19

Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   grdData.Columns(1).Width = 585
   grdData.Columns(2).Width = 585
   grdData.Columns(3).Width = 630
   grdData.Columns(4).Width = 1185
   grdData.Columns(5).Width = 1185
   grdData.Columns(6).Width = 1770
   grdData.Columns(7).Width = 1185
   grdData.Columns(8).Width = 1440
   grdData.Columns(9).Width = 1185
   grdData.Columns(10).Width = 1185

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdData, mCArray, , False)

   
mCGridEx.ColumnFormat(CONST_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_QUANTITY + 1) = cfNone
mCGridEx.ColumnFormat(CONST_UNIT_CODE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_MAKE_CODE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_PART_CODE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_PART_NAME + 1) = cfNone
mCGridEx.ColumnFormat(CONST_QUOTATION_PRICE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_TOT_QUOTATION_PRICE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_PRICE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_TOT_PRICE + 1) = cfNone

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUp020()
On Error GoTo ErrHandle
Dim errCode As Long
Dim FrmPopUp As frmEMSS621

Set FrmPopUp = New frmEMSS621
   Load FrmPopUp
   FrmPopUp.L_Screen = SCREEN_ID
   FrmPopUp.Show vbModal
If FrmPopUp.gConfirm Then
   Call ClearField(0)
   mCArray.Clear
   mCGridEx.DataClear
   sCode = FrmPopUp.gF020_no
   Unload FrmPopUp
   txtF020_no.Text = sCode
   mDOC_STATUS = ""
   If Not Loaddata(errCode, sCode) Then
      mScreenMasterMode.Mode = Initial
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      txtF020_no.Locked = False
      txtF020_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   mScreenMasterMode.Mode = Ready
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call PutData
Else
   Unload FrmPopUp
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp020")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUp020", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUp104()
On Error GoTo ErrHandle
Dim sF104_NO As String
Dim sF104_id As String
Dim errCode As Long
Dim FrmPopUp As frmEMSS620

Set FrmPopUp = New frmEMSS620
   Load FrmPopUp
   FrmPopUp.Show vbModal
If FrmPopUp.gConfirm Then
   sCode = FrmPopUp.gF104_no
   sF104_id = FrmPopUp.gF104_id
   Unload FrmPopUp
   Call ClearField(0)
   txtF104_no.Text = sCode
   mStack.F104_id = sF104_id
   If FrmPopUp.gFlag_for_repair = gFlagForRepair.Repair Then
      cboType.listindex = 0
   ElseIf FrmPopUp.gFlag_for_repair = gFlagForRepair.Stock Then
      cboType.listindex = 1
   End If
   
   If Not LoadLstF104_D(errCode, mStack.F104_id) Then GoTo BEFORE_EXIT
   Call PutData
   If Not LoadSearchOrg Then GoTo BEFORE_EXIT
   
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   
Else
   Unload FrmPopUp
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp104")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUp104", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpOgr()
On Error GoTo ErrHandle
Dim errCode As Long
'Dim FrmPopUp As frmEMSS639
'
'Set FrmPopUp = New frmEMSS639
'   Load FrmPopUp
'   FrmPopUp.Show vbModal
'If Not FrmPopUp.SelectCancel Then
'   txtTo_org_id.Text = Format_Org(FrmPopUp.gORG_CODE & FrmPopUp.gORG_SUBCODE, True)
'   txtTo_org_name.Text = FrmPopUp.gORG_NAME
'   mStack.To_org_id = FrmPopUp.gORG_ID
'   Unload FrmPopUp
'
'End If

   Dim frm As frmEMSS640
   
   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   txtTo_org_id.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
   txtTo_org_name.Text = frm.gORG_NAME
   mStack.To_org_id = frm.gORG_ID

BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOgr")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOgr", gErrhandler.LastErrMsg
End Sub

Private Sub AddItem()
On Error GoTo ErrHandle

   cboType.AddItem (gFlagForRepair.RepairName)
   cboType.AddItem (gFlagForRepair.StockName)
'   cboType.AddItem (gFlagForRepair.PrivateName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Add
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call ClearField(0)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   mLock.UnlockUI
   cmdSearchF104.SetFocus
   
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
   Dim sCode As String
   Dim errCode As Long
   If mScreenMasterMode.Mode = Add Then
      Call ClearField(0)
      mCArray.Clear
      mCGridEx.DataClear
      mScreenMasterMode.Mode = Initial
   ElseIf mScreenMasterMode.Mode = edit Then
      mScreenMasterMode.Mode = Ready
      If Trim$(txtF020_no.Text) = "" Then txtF020_no.Text = mEF020_no
      sCode = Trim$(txtF020_no.Text)
      If Not Loaddata(errCode, sCode) Then
      txtF020_no.Locked = False
      mLock.UnlockUI
      txtF020_no.SetFocus
      GoTo BEFORE_EXIT
      End If
      Call PutData
      mScreenMasterMode.Mode = Ready
   Else
      mScreenMasterMode.Mode = Initial
   End If
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   mLock.UnlockUI
   If txtF020_no.Enabled Then txtF020_no.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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
   mScreenMasterMode.Mode = edit
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call PutData
   mEF020_no = Trim$(txtF020_no.Text)
   If mDOC_STATUS = "Y" Then cmdEdit_List.Enabled = False
   txtPrice_eva.SetFocus
  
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sF020_no As String
   Dim errCode As Long
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   Dim OrgID As String
   
   If mScreenMasterMode.Mode = Add Then
      If Not Validate_DataMaster Then GoTo BEFORE_EXIT
      If Not Validate_Org(txtTo_org_id, , "ศูนย์เครื่องจักรกลผู้จัดหา") Then mLock.UnlockUI: txtTo_org_id.SetFocus: GoTo BEFORE_EXIT
      If Not getOrg(OrgCode, OrgSubCode, OrgID, OrgName, txtTo_org_id.Text) Then
         Me.Enabled = True
         If txtTo_org_id.Enabled Then
            txtTo_org_id.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      txtTo_org_id.Text = Format_Org(OrgCode & OrgSubCode)
      txtTo_org_name.Text = OrgName
      mStack.To_org_id = OrgID
      
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
      sCode = Trim$(txtF020_no.Text)
      If Not Loaddata(errCode, sCode) Then
         txtF020_no.Locked = False
         txtF020_no.SetFocus
         GoTo BEFORE_EXIT
      End If
      mScreenMasterMode.Mode = Ready
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call PutData
   'old (Taweewat 25/05/2547)
   '   mScreenMasterMode.Mode = Initial
   '   Call SetMode(Me, mScreenMasterMode.Mode)
   '   Call SetButton_UI(mScreenMasterMode.Mode)
   '   Call ClearField(0)
   '   Call mCArray.Clear
   '   Call mCGridEx.DataClear
   '   Call mCGridEx.Rebind
   '   Call PutData
   Else
      If Not Validate_DataMaster Then GoTo BEFORE_EXIT
      If Not Validate_Org(txtTo_org_id, , "ศูนย์เครื่องจักรกลผู้จัดหา") Then mLock.UnlockUI: txtTo_org_id.SetFocus: GoTo BEFORE_EXIT
      If Not getOrg(OrgCode, OrgSubCode, OrgID, OrgName, txtTo_org_id.Text) Then
         Me.Enabled = True
         If txtTo_org_id.Enabled Then
            txtTo_org_id.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      txtTo_org_id.Text = Format_Org(OrgCode & OrgSubCode)
      txtTo_org_name.Text = OrgName
      mStack.To_org_id = OrgID
      
      If Not Update_ToDB Then GoTo BEFORE_EXIT
      If Not Loaddata(errCode, sCode) Then
         txtF020_no.Locked = False
         txtF020_no.SetFocus
         GoTo BEFORE_EXIT
      End If
      mScreenMasterMode.Mode = Ready
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call PutData
   End If
   
   mLock.UnlockUI
   If txtF020_no.Enabled Then txtF020_no.SetFocus
   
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

Private Sub EditData()
On Error GoTo ErrHandle
Dim iRow As Long
Dim gridRow As Long
Dim pData(CONST_COL_COUNT) As String
Dim errCode As Long

   mTot_quotation_price = ""
   mTot_price = ""
   If Trim$(txtPrice_eva.Text) <> "" Then
      pData(CONST_QUOTATION_PRICE) = Format_Number(Trim$(txtPrice_eva.Text), 2, True)
   Else
      pData(CONST_QUOTATION_PRICE) = ""
   End If
   If Trim$(txtPrice.Text) <> "" Then
      pData(CONST_PRICE) = Format_Number(Trim$(txtPrice.Text), 2, True)
   Else
      pData(CONST_PRICE) = ""
   End If
   pData(CONST_QUANTITY) = Trim$(txtQuantity.Text)
   If pData(CONST_QUOTATION_PRICE) <> "" Then
      pData(CONST_TOT_QUOTATION_PRICE) = Format_Number(val(Format_Number(Trim$(pData(CONST_QUOTATION_PRICE)), 2, False)) * val(Trim$(pData(CONST_QUANTITY))), 2, True)
   Else
      pData(CONST_TOT_QUOTATION_PRICE) = ""
   End If
   If pData(CONST_PRICE) <> "" Then
      pData(CONST_TOT_PRICE) = Format_Number(val(Format_Number(Trim$(pData(CONST_PRICE)), 2, False)) * val(Trim$(pData(CONST_QUANTITY))), 2, True)
   Else
      pData(CONST_TOT_PRICE) = ""
   End If
   iRow = grdData.row
   mCArray.data(grdData.RowIndex(grdData.row), CONST_QUOTATION_PRICE) = pData(CONST_QUOTATION_PRICE)
   mCArray.data(grdData.RowIndex(grdData.row), CONST_PRICE) = pData(CONST_PRICE)
   mCArray.data(grdData.RowIndex(grdData.row), CONST_TOT_QUOTATION_PRICE) = pData(CONST_TOT_QUOTATION_PRICE)
   mCArray.data(grdData.RowIndex(grdData.row), CONST_TOT_PRICE) = pData(CONST_TOT_PRICE)
   'TAWEEWAT 02/06/2004 CHANGE REBINE TO REFRESH
   'mCGridEx.Rebind
   mCGridEx.RefreshRowIndex (iRow)
'   grdData.Row = iRow
'   mCGridEx.Rebind
   
   For gridRow = 1 To mCArray.ItemCount
      mTot_price = Format_Number(val(Format_Number(Trim$(mTot_price), 2, False)) + val(Format_Number(Trim$(mCArray.data(grdData.RowIndex(gridRow), CONST_TOT_PRICE)), 2, False)), 2, True)
      mTot_quotation_price = Format_Number(val(Format_Number(Trim$(mTot_quotation_price), 2, False)) + val(Format_Number(Trim$(mCArray.data(grdData.RowIndex(gridRow), CONST_TOT_QUOTATION_PRICE)), 2, False)), 2, True)
   Next
   txtSumPrice.Text = mTot_price
   txtSumPrice_eva.Text = mTot_quotation_price
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
  
End Sub


Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle

   If Not mLock Is Nothing Then Set mLock = Nothing
   Set frmEMSS620 = Nothing
   Set frmEMSS621 = Nothing
   'Set frmEMSS639 = Nothing
   Set frmEMSS640 = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   frmMainMenu.Show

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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call PutData


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEx_RowColChange")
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
            If (TypeOf obj Is SmartTextBox) Then
               If obj.Name = "txtF020_no" Then
                obj.Locked = False
               Else
                obj.Locked = True
               End If
            End If
            If (TypeOf obj Is OptionButton) Then
               obj.BackColor = &HFFFFFF
            End If
            If (TypeOf obj Is MaskEdBox) Then
               obj.Enabled = False
            End If
         Next
         cmdView(0).Enabled = cBoolTag(cmdView(0).tag)
         cmdView(1).Enabled = False
         cmdSearchF104.Visible = False
         cmdSearchF104.Enabled = False
         cmdDate.Enabled = False
         cmdEdit_List.Enabled = False
         cboType.Visible = True
         cboType.Enabled = False
         cmdCancelStatus.Visible = False
      Case Add
         If blnLoadLstF104_D Then
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Or (TypeOf obj Is ComboBox) Then
               
                  obj.Locked = False
               End If
               If (TypeOf obj Is MaskEdBox) Then
                  obj.Enabled = True
               End If
            Next
            Call ForeverLocked
            grdData.Enabled = True
            cmdView(0).Enabled = False
            cmdView(1).Enabled = True
            txtTo_org_id.Enabled = True
            
            cmdDate.Enabled = True
            cmdEdit_List.Enabled = True
            cboType.Visible = True
            cboType.Enabled = False
'            cmdSearchF104.Visible = False
'            cmdSearchF104.Enabled = False
            blnLoadLstF104_D = False
            cmdCancelStatus.value = False
         Else

            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Or (TypeOf obj Is ComboBox) Then
                  obj.Locked = True
               End If
            Next
            Call ForeverLocked
            cmdView(0).Enabled = False
            cmdView(1).Enabled = False
            cmdDate.Enabled = False
            cmdEdit_List.Enabled = False
            cboType.Visible = True
            cboType.Enabled = False
            cmdSearchF104.Visible = True
            cmdSearchF104.Enabled = True
         End If
         cmdCancelStatus.Enabled = False
        
      Case edit
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Then
                  If obj.Name = "txtF020_no" Or obj.Name = "txtPart_type" Or _
                     obj.Name = "txtInform" Or obj.Name = "txtReason" Or _
                     obj.Name = "txtTo_org_id" Or obj.Name = "txtTambon" Or _
                     obj.Name = "txtProvince" Or _
                     obj.Name = "txtPrice_eva" Or obj.Name = "txtPrice" Then
                     
                     obj.Locked = False
                  Else
                     obj.Locked = True
                  End If
               ElseIf (TypeOf obj Is ComboBox) Then
                  cboType.Locked = True
               End If
               If (TypeOf obj Is MaskEdBox) Then
                  obj.Enabled = True
               End If
            Next
            Call ForeverLocked
            grdData.Enabled = True
            cmdView(0).Enabled = False
            cmdView(1).Enabled = True
            cmdDate.Enabled = True
            cmdEdit_List.Enabled = True
            cmdSearchF104.Visible = False
            cmdSearchF104.Enabled = False
            cmdCancelStatus.value = False
            cmdCancelStatus.Enabled = False
      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name <> "txtF020_no" Then
                  obj.Locked = True
               Else
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is ComboBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
            End If
         Next obj
         cmdView(0).Enabled = cBoolTag(cmdView(0).tag)
         cmdView(1).Enabled = False
         cmdSearchF104.Visible = False
         cmdSearchF104.Enabled = False
         cmdDate.Enabled = False
         cmdEdit_List.Enabled = False
         

         cboType.Enabled = False
         
         cmdCancelStatus.Visible = True
   End Select
Call chkStatus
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

Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtUserCreate.Locked = True
   txtDateCreate.Locked = True
   txtUserModify.Locked = True
   txtDateModify.Locked = True
   txtPart_code.Locked = True
   txtPart_name.Locked = True
   txtQuantity.Locked = True
   txtSumPrice_eva.Locked = True
   txtSumPrice.Locked = True
   txtTotPrice.Locked = True
   txtTotPrice.Locked = True
   txtProvince.Locked = True
EFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField(ByRef sCode As Long)
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If sCode = 0 Then
          obj.Text = ""
         Else
            If obj.Name <> "txtF020_no" Then
               obj.Text = ""
            End If
         End If
      End If
      If (TypeOf obj Is MaskEdBox) Then
         If obj.Name = "mskDate" Then
            obj.Text = gConstMskDate
         End If
         If obj.Name = "txtTo_org_id" Then
            obj.Text = gConstOrgFormat
         End If
      End If
   Next
   mDOC_STATUS = ""
   mStatus = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Loaddata(ByRef errCode As Long, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Loaddata = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "F020_NO", sCode) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F020_NO", Trim$(txtF020_no.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

If Not CallService(gSASc, "E6_GetF020", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Get(gSASc, rcode, , , , "ใบเบิกเลขที่") Then GoTo BEFORE_EXIT
   
   Check_org = False
   Check_org_status = False
   
   mStatus = SASDGetValue(gSASc, rcode, "STATUS")
   mDOC_STATUS = SASDGetValue(gSASc, rcode, "DOC_STATUS")
   
   
If gUser.Org_ID <> SASDGetValue(gSASc, rcode, "FROM_ORG_ID") Then
   Check_org = True
ElseIf gUser.Org_ID = SASDGetValue(gSASc, rcode, "FROM_ORG_ID") And mDOC_STATUS = "Y" Then
   Check_org_status = True
End If
txtF020_no.Text = SASDGetValue(gSASc, rcode, "F020_NO")
sMskDate = SASDGetValue(gSASc, rcode, "F020_DATE")
If sMskDate <> "" Then
   mskDate.Text = ThaiDate(sMskDate)
End If
txtPart_type.Text = SASDGetValue(gSASc, rcode, "PART_TYPE")
txtInform.Text = SASDGetValue(gSASc, rcode, "INFORM")
txtReason.Text = SASDGetValue(gSASc, rcode, "PROCURE_REASON")
txtF104_no.Text = SASDGetValue(gSASc, rcode, "F104_NO")
txtF28_no.Text = SASDGetValue(gSASc, rcode, "F128_NO")
txtF26_no.Text = SASDGetValue(gSASc, rcode, "F126_NO")
txtTo_org_id.Text = Format_Org(SASDGetValue(gSASc, rcode, "TO_ORG_CODE") & "00", True)
txtTo_org_name.Text = SASDGetValue(gSASc, rcode, "TO_ORG_NAME")
If (SASDGetValue(gSASc, rcode, "FLAG_FOR_REPAIR") = "R") Then
   cboType.listindex = 0
ElseIf (SASDGetValue(gSASc, rcode, "FLAG_FOR_REPAIR") = "S") Then
   cboType.listindex = 1
End If

If (SASDGetValue(gSASc, rcode, "ORG_LEVEL") = "R") Then
   txtFrom_org_name.Text = SASDGetValue(gSASc, rcode, "FROM_ORG_NAME")

ElseIf (SASDGetValue(gSASc, rcode, "ORG_LEVEL") = "P") Then
   txtFrom_org_name.Text = SASDGetValue(gSASc, rcode, "ORG_NAME")
   txtFrom1.Text = SASDGetValue(gSASc, rcode, "FROM_ORG_NAME")
End If
txtTambon.Text = SASDGetValue(gSASc, rcode, "TAMBON")
txtProvince.Text = SASDGetValue(gSASc, rcode, "PRV_NAME")
sUsrCreate = SASDGetValue(gSASc, rcode, "CREATE_USER")
sUsrCreateDate = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
sUsrUpdate = SASDGetValue(gSASc, rcode, "UPDATE_USER")
sUsrUpdateDate = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
txtUserCreate.Text = sUsrCreate
txtDateCreate.Text = ThaiDate(sUsrCreateDate)
txtUserModify.Text = sUsrUpdate
txtDateModify.Text = ThaiDate(sUsrUpdateDate)
mStack.F020_id = SASDGetValue(gSASc, rcode, "F020_ID")
mStack.F104_id = SASDGetValue(gSASc, rcode, "F104_ID")
mStack.To_org_id = SASDGetValue(gSASc, rcode, "TO_ORG_ID")
mStack.Tot_lst = SASDGetValue(gSASc, rcode, "TOT_LIST")
mStack.Tot_price = SASDGetValue(gSASc, rcode, "TOT_PRICE")

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
RowCount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

mTot_quotation_price = ""
mTot_price = ""
For i = 0 To RowCount - 1
   pData(CONST_NO) = i + 1
   pData(CONST_QUANTITY) = SASDGetValue_Array(gSASc, rcode, "QUANTITY", i)
   pData(CONST_UNIT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
   pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSASc, rcode, "MAKE_CODE", i)
   pData(CONST_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
   pData(CONST_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
   pData(CONST_QUOTATION_PRICE) = Trim$(SASDGetValue_Array(gSASc, rcode, "QUOTATION_PRICE", i))
   If pData(CONST_QUOTATION_PRICE) <> "" Then
      pData(CONST_QUOTATION_PRICE) = Format_Number(pData(CONST_QUOTATION_PRICE), 2, True)
      pData(CONST_TOT_QUOTATION_PRICE) = Format_Number(val(Trim$(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i))) * val(Format_Number(Trim$(SASDGetValue_Array(gSASc, rcode, "QUOTATION_PRICE", i)), 2, False)), 2, True)
      mTot_quotation_price = Format_Number(val(Format_Number(mTot_quotation_price, 2, False)) + val(Format_Number(Trim$(pData(CONST_TOT_QUOTATION_PRICE)), 2, False)), 2, True)
      'old taweewat 25/052547
      'mTot_quotation_price = Format_Number(val(mTot_quotation_price) + val(Format_Number(Trim$(pData(CONST_TOT_QUOTATION_PRICE)), 2, False)), 2, True)
   Else
      pData(CONST_TOT_QUOTATION_PRICE) = ""
      mTot_quotation_price = ""
   End If
   pData(CONST_PRICE) = Trim$(SASDGetValue_Array(gSASc, rcode, "PRICE", i))
   If pData(CONST_PRICE) <> "" Then
      pData(CONST_PRICE) = Format_Number(pData(CONST_PRICE), 2, True)
      pData(CONST_TOT_PRICE) = Format_Number(val(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i)) * val(Format_Number(Trim$(SASDGetValue_Array(gSASc, rcode, "PRICE", i)), 2, False)), 2, True)
      mTot_price = Format_Number(val(Format_Number(mTot_price, 2, False)) + val(Format_Number(Trim$(pData(CONST_TOT_PRICE)), 2, False)), 2, True)
   Else
      pData(CONST_TOT_PRICE) = ""
      mTot_price = ""
   End If
   
   pData(CONST_F020_ID) = SASDGetValue_Array(gSASc, rcode, "F020_ID", i)
   pData(CONST_PART_ID) = SASDGetValue_Array(gSASc, rcode, "PART_ID", i)
   pData(CONST_MAKE_ID) = SASDGetValue_Array(gSASc, rcode, "MAKE_ID", i)
   pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSASc, rcode, "MAKE_NAME", i)
   pData(CONST_UNIT_ID) = SASDGetValue_Array(gSASc, rcode, "UNIT_ID", i)
   pData(CONST_UNIT_CODE) = SASDGetValue_Array(gSASc, rcode, "UNIT_CODE", i)
   pData(CONST_NO) = SASDGetValue_Array(gSASc, rcode, "F020_ORDER_N", i)
  
   mCArray.Add pData
  
Next
chkStatus
mCGridEx.Rebind
Loaddata = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub chkStatus()
On Error GoTo ErrHandle
   Dim bStatus As Boolean
   
   
   If Not Check_org Then
      If mStatus = gSTATUS_OK And mDOC_STATUS = gSTATUS_CANCEL Then
         cmdCancelStatus.Enabled = True And (mScreenMasterMode.Mode = Ready) And cBoolTag(cmdCancelStatus.tag)
         cmdCancelStatus.Visible = True And (mScreenMasterMode.Mode = Ready)
         cmdUndoCancel.Visible = False
         cmdUndoCancel.Enabled = False
      ElseIf mStatus = gSTATUS_CANCEL And mDOC_STATUS = gSTATUS_CANCEL Then
         cmdCancelStatus.Enabled = False
         cmdCancelStatus.Visible = False
         cmdUndoCancel.Visible = True And (mScreenMasterMode.Mode = Ready)
         cmdUndoCancel.Enabled = True And (mScreenMasterMode.Mode = Ready) And cBoolTag(cmdUndoCancel.tag)
      Else
         cmdCancelStatus.Enabled = False
         cmdCancelStatus.Visible = False
         cmdUndoCancel.Visible = False
         cmdUndoCancel.Enabled = False
      End If
   Else
      cmdCancelStatus.Enabled = False
      cmdCancelStatus.Visible = False
      cmdUndoCancel.Visible = False
      cmdUndoCancel.Enabled = False
   End If
   
   If mStatus = gSTATUS_OK Then
      bStatus = True
   Else
      bStatus = False
   End If
   
   
   If Check_org = True Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   ElseIf Check_org_status = True Then
      cmdEdit.Enabled = True And cBoolTag(cmdEdit.tag) And bStatus And (mScreenMasterMode.Mode = Ready)
      cmdDelete.Enabled = True And cBoolTag(cmdDelete.tag) And bStatus And (mScreenMasterMode.Mode = Ready)
      txtTo_org_id.Enabled = True
      cmdView(1).Enabled = True
   Else
      'txtTo_org_id.enabled = False
      'cmdView(1).Enabled = True
      cmdEdit.Enabled = True And cBoolTag(cmdEdit.tag) And bStatus And (mScreenMasterMode.Mode = Ready)
      cmdDelete.Enabled = True And cBoolTag(cmdDelete.tag) And bStatus And (mScreenMasterMode.Mode = Ready)
   End If
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Sub
Private Function LoadLstF104_D(ByRef errCode As Long, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pMsg As String
Dim pMsgDetail As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim i As Long
LoadLstF104_D = False
blnLoadLstF104_D = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F104_ID", sCode) Then GoTo BEFORE_EXIT


If Not CallService(gSASc, "E6_LstF104_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")

If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadLstF104_D = True
   errCode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      gDetail = pMsg
      Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgDetail), pMsg, vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
RowCount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String
mTot_quotation_price = ""
mTot_price = ""
For i = 0 To RowCount - 1
   pData(CONST_NO) = i + 1
   pData(CONST_F104_ID) = SASDGetValue_Array(gSASc, rcode, "F104_ID", i)
   pData(CONST_PART_ID) = SASDGetValue_Array(gSASc, rcode, "PART_ID", i)
   pData(CONST_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
   pData(CONST_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
   pData(CONST_PART_TYPE_ID) = SASDGetValue_Array(gSASc, rcode, "PART_TYPE_ID", i)
   pData(CONST_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_TYPE_CODE", i)
   pData(CONST_PART_TYPE_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_TYPE_NAME", i)
   pData(CONST_UNIT_ID) = SASDGetValue_Array(gSASc, rcode, "UNIT_ID", i)
   pData(CONST_UNIT_CODE) = SASDGetValue_Array(gSASc, rcode, "UNIT_CODE", i)
   pData(CONST_UNIT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
   pData(CONST_QUANTITY) = SASDGetValue_Array(gSASc, rcode, "QUANTITY", i)
   pData(CONST_MAKE_ID) = SASDGetValue_Array(gSASc, rcode, "MAKE_ID", i)
   pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSASc, rcode, "MAKE_CODE", i)
   pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSASc, rcode, "MAKE_NAME", i)
   pData(CONST_QUANTITY) = SASDGetValue_Array(gSASc, rcode, "QUANTITY", i)
   pData(CONST_NO) = SASDGetValue_Array(gSASc, rcode, "PART_ORDER", i)
   
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadLstF104_D = True
blnLoadLstF104_D = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadLstF104_D")
   Err.Raise gErrhandler.LastErrNo, "LoadLstF104_D", gErrhandler.LastErrMsg
End Function

Private Function LoadData_GetOrg() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim RowCount As Long
Dim pData() As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim msgthai As String
   LoadData_GetOrg = False
   
   sCode = Format_Org(Trim$(txtTo_org_id.Text), False)
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
'    ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      gDetail = gSASc.GetLastError
'      Call MsgBox(GetMsg(Load_Data_Fail), vbExclamation)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, "E6_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
   Select Case val(sData)
   
      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         msgthai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
         Call MsgBox(GetMsg(No_Data_Found, msgthai), vbExclamation, MSG_TITLE_EXCLAMATION)
         'Call MsgBox(GetMsg(Invalid_Data), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_DUPLICATE_DATA ' 1003
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         msgthai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
         Call MsgBox(GetMsg(No_Data_Found, msgthai), vbExclamation, MSG_TITLE_EXCLAMATION)
         'Call MsgBox(GetMsg(Duplicate_Data), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_DATA_NOT_FOUND ' 1004
         'LoadData_GetOrg = True
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         msgthai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
         Call MsgBox(GetMsg(No_Data_Found, msgthai), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_INVALID_PRECONDITION ' 1005
         gDetail = pMsg
         Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgDetail), pMsg, vbInformation, MSG_TITLE_INFORMATION)
         GoTo BEFORE_EXIT
      Case RET_INVALID_DATABASE ' 1006
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         msgthai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
         Call MsgBox(GetMsg(No_Data_Found, msgthai), vbExclamation, MSG_TITLE_EXCLAMATION)
         'Call MsgBox(GetMsg(Edit_Data_Fail), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_OVER_MAX_LIMIT_ROW ' 1007
   End Select
   'mCArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   For i = 0 To RowCount - 1
      mStack.To_org_id = gSASc.SASDGetValue(rcode, "ORG_ID" & "[" & i & "]")
      txtTo_org_id.Text = Format_Org(gSASc.SASDGetValue(rcode, "ORG_CODE" & "[" & i & "]") & gSASc.SASDGetValue(rcode, "ORG_SUBCODE" & "[" & i & "]"), True)
      txtTo_org_name.Text = gSASc.SASDGetValue(rcode, "ORG_NAME" & "[" & i & "]")
   Next i

   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   LoadData_GetOrg = True

BEFORE_EXIT:
   sCode = ""
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   sCode = ""
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_GetOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function LoadSearchOrg() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim strPRV_NAME As String
Dim strADDR_TUMBON As String
Dim i As Long
   LoadSearchOrg = False
   Set mCArrayOrg = New CgrdArray
   Call mCArrayOrg.init(CONST_ORG_COUNT)
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "U") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
'    ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_SrhOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      gDetail = gSASc.GetLastError
'      Call MsgBox(GetMsg(Load_Data_Fail), vbExclamation)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E6_SrhOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   Select Case val(sData)
   
      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Invalid_Data), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_DUPLICATE_DATA ' 1003
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Duplicate_Data), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_DATA_NOT_FOUND ' 1004
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(No_Data_Found), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_INVALID_PRECONDITION ' 1005
         GoTo BEFORE_EXIT
      Case RET_INVALID_DATABASE ' 1006
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(edit_Data_Fail), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_OVER_MAX_LIMIT_ROW ' 1007
   End Select
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(CONST_ORG_COUNT - 1) As String
   
   For i = 0 To RowCount - 1
      pData(CONST_ORG_ID) = gSASc.SASDGetValue(rcode, "ORG_ID" & "[" & i & "]")
      pData(CONST_ORG_CODE) = gSASc.SASDGetValue(rcode, "ORG_CODE" & "[" & i & "]") & "-" & gSASc.SASDGetValue(rcode, "ORG_SUBCODE" & "[" & i & "]")
      pData(CONST_ORG_NAME) = gSASc.SASDGetValue(rcode, "ORG_NAME" & "[" & i & "]")
      pData(CONST_ORG_ID_PARENT) = gSASc.SASDGetValue(rcode, "ORG_ID_PARENT" & "[" & i & "]")
      If (gSASc.SASDGetValue(rcode, "ORG_CENTER" & "[" & i & "]") = "Y") Then
         pData(CONST_ORG_CENTER) = "ส่วนกลาง"
      ElseIf (gSASc.SASDGetValue(rcode, "ORG_CENTER" & "[" & i & "]") = "N") Then
         pData(CONST_ORG_CENTER) = "ภูมิภาค"
      End If

      If (gSASc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "C") Then
         pData(CONST_ORG_TASK) = "งานก่อสร้าง"
      ElseIf (gSASc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "M") Then
         pData(CONST_ORG_TASK) = "งานบำรุง"
      ElseIf (gSASc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "S") Then
         pData(CONST_ORG_TASK) = "สนับสนุน"
      End If

      If (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "D") Then
         pData(CONST_ORG_LEVEL) = "กรม"
      ElseIf ((gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "1") Or (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "R")) Then
         pData(CONST_ORG_LEVEL) = "สำนัก / ศูนย์ / กอง"
      ElseIf ((gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "2") Or (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "P")) Then
         pData(CONST_ORG_LEVEL) = "แขวง / โครงการ / ส่วน"
      ElseIf ((gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "3") Or (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "A")) Then
         pData(CONST_ORG_LEVEL) = "หมวด"
      End If

      If (gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]") = "Y") Then
         pData(CONST_STATUS) = "ใช้งาน"
      ElseIf (gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]") = "N") Then
         pData(CONST_STATUS) = "ยกเลิก"
      End If
      
      If i = 0 Then
         strPRV_NAME = gSASc.SASDGetValue(rcode, "PRV_NAME" & "[" & i & "]")
         strADDR_TUMBON = gSASc.SASDGetValue(rcode, "ADDR_TUMBON" & "[" & i & "]")
      End If
      
      mCArrayOrg.Add pData
   
   
   If pData(CONST_ORG_LEVEL) = "สำนัก / ศูนย์ / กอง" Then
      txtFrom_org_name.Text = pData(CONST_ORG_NAME)
   ElseIf pData(CONST_ORG_LEVEL) = "แขวง / โครงการ / ส่วน" Then
      txtFrom_org_name.Text = pData(CONST_ORG_ID_PARENT)
      txtFrom1.Text = pData(CONST_ORG_NAME)
   End If
   
   Next i
   
   txtProvince.Text = strPRV_NAME
   txtTambon.Text = strADDR_TUMBON
   
   LoadSearchOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadSearchOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub PutData()
On Error GoTo ErrHandle
Dim sMachine As String, sMachineID As String
Dim i As Long
If mCArray.ItemCount > 0 Then
   txtMake_code.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_CODE))
   txtMake_name.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_NAME))
   txtPart_code.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_CODE))
   txtPart_name.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_NAME))
   txtQuantity.Text = Trim$(mCArray.data(grdData.RowIndex(grdData.row), CONST_QUANTITY))
   txtPrice_eva.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_QUOTATION_PRICE)
   txtPrice.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PRICE)
   txtTotPrice_eva.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_TOT_QUOTATION_PRICE)
   txtTotPrice.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_TOT_PRICE)
   txtSumPrice_eva.Text = mTot_quotation_price
   txtSumPrice.Text = mTot_price

End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub txtF020_no_Change()
On Error GoTo ErrHandle

If mScreenMasterMode.Mode = Initial Or mScreenMasterMode.Mode = Ready Then
   mScreenMasterMode.Mode = Initial
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call ClearField(1)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   mOld_Doc_no = ""
   mStatus = ""
   mDOC_STATUS = ""
   chkStatus
ElseIf mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtF020_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim errCode As Long

 If KeyCode = vbKeyReturn Then
 
   If Not CheckKeyDown_Permission(cmdView(0).tag, KeyCode) Then
      GoTo BEFORE_EXIT
   End If
 
   If mScreenMasterMode.Mode = Add Then
      GoTo BEFORE_EXIT
   ElseIf mScreenMasterMode.Mode = Initial Or mScreenMasterMode.Mode = Ready Then
      If Not Validate_DataMaster Then
         GoTo BEFORE_EXIT
      Else
          If Trim$(mOld_Doc_no) <> Trim$(txtF020_no.Text) Then
                mScreenMasterMode.Mode = Ready
                Call SetMode(Me, mScreenMasterMode.Mode)
                Call SetButton_UI(mScreenMasterMode.Mode)
                sCode = Trim$(txtF020_no.Text)
                If Not Loaddata(errCode, sCode) Then
                   mScreenMasterMode.Mode = Initial
                   Call SetMode(Me, mScreenMasterMode.Mode)
                   Call SetButton_UI(mScreenMasterMode.Mode)
                   Call chkStatus
                   txtF020_no.Locked = False
                   txtF020_no.SetFocus
                   mOld_Doc_no = ""
                   GoTo BEFORE_EXIT
                End If
                mOld_Doc_no = Trim$(txtF020_no.Text)
          End If
      End If
   Else
      SendKeys "{TAB}"
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sF020_no As String
Dim sTo_org_id As String
Dim sF104_id As String
Dim sF020_date As String
Dim sPart_type As String
Dim sTambon As String
Dim sInform As String
Dim sReason As String
Dim sTot_lst As String
Dim sTot_price As String
Dim s_aF020_id As String
Dim s_aPart_id As String
Dim s_aUnit_id As String
Dim s_aQuantity As String
Dim s_aPart_order As String
Dim s_aQuotation_price As String
Dim s_aPrice As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Insert_ToDB = False

sF020_no = Trim$(txtF020_no.Text)
'sTo_org_id = Trim$(txtTo_org_id.Text)
sTo_org_id = Trim$(mStack.To_org_id)
sF104_id = mStack.F104_id
sF020_date = Trim$(mskDate.Text)
If Trim$(txtPart_type.Text) <> "" Then
   sPart_type = Trim$(txtPart_type.Text)
End If
If Trim$(txtTambon.Text) <> "" Then
   sTambon = Trim$(txtTambon.Text)
End If
sInform = Trim$(txtInform.Text)
If Trim$(txtReason.Text) <> "" Then
   sReason = Trim$(txtReason.Text)
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F020_NO", sF020_no) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", sTo_org_id) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F104_ID", sF104_id) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F020_DATE", DateDMY2YMD(sF020_date)) Then GoTo BEFORE_EXIT
If Not sPart_type = "" Then
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE", sPart_type) Then GoTo BEFORE_EXIT
End If
If Not sTambon = "" Then
   If Not SASDAddVar(gSASc, pSASD, "TAMBON", sTambon) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "INFORM", sInform) Then GoTo BEFORE_EXIT
If Not sReason = "" Then
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_REASON", sReason) Then GoTo BEFORE_EXIT
End If

'ROW_COUNT
lngRowCount = 0
For i = 1 To mCArray.ItemCount

  If Trim$(mCArray.data(i, CONST_F020_ID)) = "" Then
  

      s_aPart_id = Trim$(mCArray.data(i, CONST_PART_ID))
      s_aUnit_id = Trim$(mCArray.data(i, CONST_UNIT_ID))
      s_aQuantity = Trim$(mCArray.data(i, CONST_QUANTITY))
      If Trim$(mCArray.data(i, CONST_QUOTATION_PRICE)) <> "" Then
         s_aQuotation_price = Format_Number(Trim$(mCArray.data(i, CONST_QUOTATION_PRICE)), 2, False)
      Else
         s_aQuotation_price = Trim$(mCArray.data(i, CONST_QUOTATION_PRICE))
      End If
      If Trim$(mCArray.data(i, CONST_PRICE)) <> "" Then
         s_aPrice = Format_Number(Trim$(mCArray.data(i, CONST_PRICE)), 2, False)
      Else
         s_aPrice = Trim$(mCArray.data(i, CONST_PRICE))
      End If
      
      s_aPart_order = Trim$(mCArray.data(i, CONST_NO))
      
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", s_aPart_id, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", s_aUnit_id, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", s_aQuantity, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "QUOTATION_PRICE", s_aQuotation_price, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", s_aPrice, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER", s_aPart_order, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
      mStack.Tot_price = val(mStack.Tot_price) + val(s_aPrice)
 End If
Next
mStack.Tot_lst = CStr(lngRowCount)

If Not SASDAddVar(gSASc, pSASD, "TOT_LIST", mStack.Tot_lst) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "TOT_PRICE", CStr(mStack.Tot_price)) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'mServiceName = "E6_InsF020"
'rcode = gSASc.CallService(mServiceName, pSASD, 60)
'
'If rcode <= 0 Then
'   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
If Not CallService(gSASc, "E6_InsF020", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Insert(gSASc, rcode) Then
   GoTo BEFORE_EXIT
End If

mStack.To_org_id = ""
Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function
Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sF020_id As String
Dim sF020_no As String
Dim sTo_org_id As String
Dim sF104_id As String
Dim sF020_date As String
Dim sPart_type As String
Dim sTambon As String
Dim sInform As String
Dim sReason As String
Dim sTot_lst As String
Dim sTot_price As String
Dim s_aF020_id As String
Dim s_aPart_id As String
Dim s_aUnit_id As String
Dim s_aQuantity As String
Dim s_aQuotation_price As String
Dim s_aPart_order As String
Dim s_aPrice As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim msgthai As String
Update_ToDB = False

sF020_no = Trim$(txtF020_no.Text)
'sTo_org_id = Trim$(txtTo_org_id.Text)
sTo_org_id = Trim$(mStack.To_org_id)
'sTo_org_id = Trim$(mStack.To_org_id)
sF104_id = mStack.F104_id
sF020_date = Trim$(mskDate.Text)
If Trim$(txtPart_type.Text) <> "" Then
   sPart_type = Trim$(txtPart_type.Text)
End If
If Trim$(txtTambon.Text) <> "" Then
   sTambon = Trim$(txtTambon.Text)
End If
sInform = Trim$(txtInform.Text)
If Trim$(txtReason.Text) <> "" Then
   sReason = Trim$(txtReason.Text)
End If
sF020_id = mStack.F020_id
sTot_lst = mStack.Tot_lst
sTot_price = mStack.Tot_price

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F020_ID", sF020_id) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F020_NO", sF020_no) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", sTo_org_id) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F104_ID", sF104_id) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F020_DATE", DateDMY2YMD(sF020_date)) Then GoTo BEFORE_EXIT
If Not sPart_type = "" Then
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE", sPart_type) Then GoTo BEFORE_EXIT
End If
If Not sTambon = "" Then
   If Not SASDAddVar(gSASc, pSASD, "TAMBON", sTambon) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "INFORM", sInform) Then GoTo BEFORE_EXIT
If Not sReason = "" Then
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_REASON", sReason) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "TOT_LIST", sTot_lst) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "TOT_PRICE", sTot_price) Then GoTo BEFORE_EXIT

'ROW_COUNT
lngRowCount = 0
For i = 1 To mCArray.ItemCount

  If Trim$(mCArray.data(i, CONST_F020_ID)) <> "" Then
  
      s_aF020_id = Trim$(mCArray.data(i, CONST_F020_ID))
      s_aPart_id = Trim$(mCArray.data(i, CONST_PART_ID))
      s_aUnit_id = Trim$(mCArray.data(i, CONST_UNIT_ID))
      s_aQuantity = Trim$(mCArray.data(i, CONST_QUANTITY))
      
      
      If Trim$(mCArray.data(i, CONST_QUOTATION_PRICE)) <> "" Then
         s_aQuotation_price = Format_Number(Trim$(mCArray.data(i, CONST_QUOTATION_PRICE)), 2, False)
      Else
         s_aQuotation_price = Trim$(mCArray.data(i, CONST_QUOTATION_PRICE))
      End If
      If Trim$(mCArray.data(i, CONST_PRICE)) <> "" Then
         s_aPrice = Format_Number(Trim$(mCArray.data(i, CONST_PRICE)), 2, False)
      Else
         s_aPrice = Trim$(mCArray.data(i, CONST_PRICE))
      End If
      
      s_aPart_order = Trim$(mCArray.data(i, CONST_NO))
      
      If Not SASDAddVar_Array(gSASc, pSASD, "F020_ID", s_aF020_id, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", s_aPart_id, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", s_aUnit_id, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", s_aQuantity, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "QUOTATION_PRICE", s_aQuotation_price, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", s_aPrice, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER", s_aPart_order, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
      
 End If
Next

If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT


If Not CallService(gSASc, "E6_UpdF020", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Update(gSASc, rcode) Then
   GoTo BEFORE_EXIT
End If

txtUserModify.Text = Trim$(SASDGetValue(gSASc, rcode, "UPDATE_USER"))
txtDateModify.Text = Trim$(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function
Private Function Cancel_F020(serviceOption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sF104_id As String
Dim sF020_id As String
Dim mServiceName As String
Dim sDataThai As String
Cancel_F020 = False
sF020_id = mStack.F020_id
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F020_ID", sF020_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT


   
   If Not CallService(gSASc, "E6_CancelF020", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT


Cancel_F020 = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cancel_F020")
   Err.Raise gErrhandler.LastErrNo, "Cancel_F020", gErrhandler.LastErrMsg
End Function
Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
'Dim sTo_org_id As String
Dim sF104_id As String
Dim sF020_id As String
Dim mServiceName As String
Dim sDataThai As String
Delete_ToDB = False

'sTo_org_id = Trim$(mStack.To_org_id)
sF104_id = mStack.F104_id
sF020_id = mStack.F020_id

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "F020_ID", sF020_id) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PART_REQ_ID", sF104_id) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT


If Not CallService(gSASc, "E6_DelF020", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Then
   sDataThai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_DATABASE Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & "มีข้อมูลแล้ว"), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub txtPrice_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      txtTotPrice.Text = ""
   End If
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

Private Sub txtPrice_eva_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      txtTotPrice_eva.Text = ""
   End If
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

Private Sub txtPrice_eva_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim tmp_price As String
   
   If Trim$(txtPrice_eva.Text) = "" Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      If Trim$(txtPrice_eva.Text) <> "" Then
         
         tmp_price = Format_Number(Trim$(txtPrice_eva.Text), 2, True)
         If Len(tmp_price) > 12 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาประมาณ หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtPrice_eva.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not IsNumeric(txtPrice_eva.Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาประมาณ หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtPrice_eva.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         txtPrice_eva.Text = Format_Number(Trim$(txtPrice_eva.Text), 2, True)
         txtTotPrice_eva.Text = Format_Number((val(Format_Number(Trim$(txtPrice_eva.Text), 2, False)) * val(Trim$(txtQuantity.Text))), 2, True)
      Else
         txtPrice_eva.Text = ""
         txtTotPrice_eva.Text = ""
      End If
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_eva_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim tmp_price As String

   If Trim$(txtPrice.Text) = "" Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      If Trim$(txtPrice.Text) <> "" Then
         
         tmp_price = Format_Number(Trim$(txtPrice.Text), 2, True)
         If Len(tmp_price) > 12 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาจริง หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtPrice.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not IsNumeric(txtPrice.Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาจริง หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtPrice.SetFocus
            GoTo BEFORE_EXIT
         End If
         txtPrice.Text = Format_Number(Trim$(txtPrice.Text), 2, True)
         txtTotPrice.Text = Format_Number((val(Format_Number(Trim$(txtPrice.Text), 2, False)) * val(Trim$(txtQuantity.Text))), 2, True)
      Else
         txtPrice.Text = ""
         txtTotPrice.Text = ""
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function Validate_DataMaster() As Boolean
On Error GoTo ErrHandle
Validate_DataMaster = False
If mScreenMasterMode.Mode = Initial Or mScreenMasterMode.Mode = Ready Then
   If Trim$(txtF020_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ใบเบิกเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF020_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtF020_no.Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ใบเบิกเลขที่", "ห้ามระบุเกิน 20 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF020_no.SetFocus
      GoTo BEFORE_EXIT
   End If
ElseIf mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
   
   If Trim$(txtF104_no.Text) = "" Then
      Call MsgBox("กรุณาเลือก เอกสาร พ.1-04", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cmdSearchF104.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtF020_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ใบเบิกเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF020_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtF020_no.Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ใบเบิกเลขที่", "ห้ามระบุเกิน 20 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF020_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate.Text, True, , "วันที่") Then
      mLock.UnlockUI
      mskDate.Enabled = True
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtInform.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้อนุมัติจัดหา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtInform.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtInform.Text)) > 50 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ผู้อนุมัติจัดหา", "ห้ามระบุเกิน 50 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtInform.SetFocus
      GoTo BEFORE_EXIT
   End If
'   If Trim$(txtTo_org_id.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลผู้จัดหา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtTo_org_id.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Not IsNumeric(txtTo_org_id.Text) Or Len(Trim$(txtTo_org_id.Text)) > 9 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลผู้จัดหา", "กรุณาระบุแต่ตัวเลขและไม่เกิน 9 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtTo_org_id.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(txtTambon.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ตำบล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtTambon.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Len(Trim$(txtTambon.Text)) > 50 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ตำบล", "ห้ามระบุเกิน 50 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtTambon.SetFocus
'      GoTo BEFORE_EXIT
'   End If
End If

Validate_DataMaster = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DataMaster")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataMaster", gErrhandler.LastErrMsg
End Function

Private Function Validate_DataDetail() As Boolean
On Error GoTo ErrHandle
Validate_DataDetail = False


'   If Trim$(txtPrice_eva.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาประมาณ หน่วยละ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtPrice_eva.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Trim$(txtPrice_eva.Text) <> "" Then
      If Not IsNumeric(txtPrice_eva.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาประมาณ หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtPrice_eva.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not CheckNumberFloating(txtPrice_eva.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาประมาณ หน่วยละ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtPrice_eva.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

'   If Trim$(txtPrice.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาจริง หน่วยละ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtPrice.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Trim$(txtPrice.Text) <> "" Then
      If Not IsNumeric(txtPrice.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาจริง หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtPrice.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not CheckNumberFloating(txtPrice.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาจริง หน่วยละ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtPrice.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

Validate_DataDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DataDetail")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDetail", gErrhandler.LastErrMsg
End Function

Private Sub txtTo_org_id_Change()
On Error GoTo ErrHandle

If mScreenMasterMode.Mode = Initial Or mScreenMasterMode.Mode = Ready Then
   GoTo BEFORE_EXIT
ElseIf mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
   txtTo_org_name.Text = ""
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtTo_org_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   Dim OrgID As String
   
   If KeyCode = 13 Then
      If Not Validate_Org(txtTo_org_id, , "ศูนย์เครื่องจักรกลผู้จัดหา") Then mLock.UnlockUI: txtTo_org_id.SetFocus: GoTo BEFORE_EXIT
      If Not getOrg(OrgCode, OrgSubCode, OrgID, OrgName, txtTo_org_id.Text) Then
         GoTo BEFORE_EXIT
      End If
      
      txtTo_org_id.Text = Format_Org(OrgCode & OrgSubCode)
      txtTo_org_name.Text = OrgName
      mStack.To_org_id = OrgID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTo_org_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

