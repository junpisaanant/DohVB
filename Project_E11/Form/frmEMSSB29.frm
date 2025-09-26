VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB29 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ห"
   ClientHeight    =   7215
   ClientLeft      =   825
   ClientTop       =   2175
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7215
   ScaleMode       =   0  'User
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin EMS_Control.SmartTab tabMenu 
      Height          =   315
      Left            =   0
      TabIndex        =   123
      Top             =   880
      Width           =   2385
      _ExtentX        =   4207
      _ExtentY        =   556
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
   Begin EMS.SmartTextBox txtRePair_Cost_Desc 
      Height          =   315
      Left            =   5280
      TabIndex        =   8
      Top             =   720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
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
   End
   Begin EMS.SmartTextBox txtConsign_Loc 
      Height          =   315
      Left            =   5520
      TabIndex        =   7
      Top             =   365
      Width           =   2775
      _ExtentX        =   4895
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
   Begin EMS.SmartTextBox txtSection 
      Height          =   315
      Left            =   5520
      TabIndex        =   5
      Top             =   0
      Width           =   2775
      _ExtentX        =   4895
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
   Begin EMS.SmartTextBox txtDepartment 
      Height          =   315
      Left            =   1560
      TabIndex        =   4
      Top             =   0
      Width           =   2175
      _ExtentX        =   3836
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
   Begin EMS.SmartTextBox txtInForm 
      Height          =   315
      Left            =   1560
      TabIndex        =   6
      Top             =   365
      Width           =   2175
      _ExtentX        =   3836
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
   Begin VB.ComboBox cboExpect_Date_Type 
      Height          =   315
      Left            =   8460
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   75
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1320
      TabIndex        =   76
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2560
      TabIndex        =   77
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3805
      TabIndex        =   78
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5040
      TabIndex        =   79
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9105
      TabIndex        =   80
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdF409_No 
      Caption         =   "..."
      Height          =   300
      Left            =   11340
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   30
      Width           =   300
   End
   Begin EMS.SmartTextBox txtF409_No 
      Height          =   315
      Left            =   10050
      TabIndex        =   0
      Top             =   30
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin EMS.SmartTextBox txtExpect_Date 
      Height          =   315
      Left            =   8040
      TabIndex        =   9
      Top             =   720
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      InputStyle      =   1
      MaxValue        =   0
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
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Index           =   0
      Left            =   10050
      TabIndex        =   2
      Top             =   390
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Index           =   0
      Left            =   11340
      Style           =   1  'Graphical
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   390
      Width           =   315
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   81
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   82
      Top             =   6720
      Width           =   1215
   End
   Begin VB.Frame fraF409 
      BackColor       =   &H00E8EFE0&
      Height          =   5475
      Left            =   0
      TabIndex        =   11
      Top             =   1200
      Width           =   11700
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้เห็นสมควรให้ซ่อม"
         Height          =   1095
         Left            =   4225
         TabIndex        =   46
         Top             =   3840
         Width           =   4335
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   4
            Left            =   3780
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   600
            Width           =   315
         End
         Begin EMS.SmartTextBox txtReason_Position 
            Height          =   315
            Left            =   930
            TabIndex        =   48
            Top             =   600
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   4
            Left            =   2685
            TabIndex        =   49
            Top             =   600
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboReason_Name 
            Height          =   315
            Left            =   930
            TabIndex        =   47
            Top             =   240
            Width           =   3180
            _ExtentX        =   5609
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
         Begin VB.Label lblวันที่1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2325
            TabIndex        =   114
            Top             =   630
            Width           =   315
         End
         Begin VB.Label lblตำแหน่ง1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   113
            Top             =   630
            Width           =   600
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้ขอซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   1095
         Left            =   120
         TabIndex        =   41
         Top             =   3840
         Width           =   4095
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   3540
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   600
            Width           =   315
         End
         Begin EMS.SmartTextBox txtRequest_Position 
            Height          =   315
            Left            =   765
            TabIndex        =   43
            Top             =   600
            Width           =   1260
            _ExtentX        =   2223
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   2445
            TabIndex        =   44
            Top             =   600
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboRequest_Name 
            Height          =   315
            Left            =   165
            TabIndex        =   42
            Top             =   240
            Width           =   3720
            _ExtentX        =   6562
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
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2085
            TabIndex        =   112
            Top             =   630
            Width           =   315
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   111
            Top             =   630
            Width           =   600
         End
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   840
         TabIndex        =   40
         Top             =   3500
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   10005
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   3120
         Width           =   315
      End
      Begin EMS.SmartTextBox txtInvoice_No 
         Height          =   315
         Left            =   5880
         TabIndex        =   36
         Top             =   3120
         Width           =   1975
         _ExtentX        =   3493
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4350
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   3120
         Width           =   315
      End
      Begin EMS.SmartTextBox txtConsign_By 
         Height          =   315
         Left            =   840
         TabIndex        =   33
         Top             =   3120
         Width           =   1815
         _ExtentX        =   3201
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
      Begin VB.CheckBox chkApprove 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อนุมัติ"
         Height          =   255
         Left            =   10800
         TabIndex        =   39
         Top             =   3190
         Width           =   735
      End
      Begin VB.Frame fraApprover 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้อนุมัติ"
         ForeColor       =   &H00000000&
         Height          =   1455
         Left            =   8600
         TabIndex        =   51
         Top             =   3480
         Width           =   3015
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   5
            Left            =   2055
            Style           =   1  'Graphical
            TabIndex        =   55
            Top             =   960
            Width           =   315
         End
         Begin EMS.SmartTextBox txtApprovePosition 
            Height          =   315
            Left            =   960
            TabIndex        =   53
            Top             =   600
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   5
            Left            =   960
            TabIndex        =   54
            Top             =   960
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboApproveName 
            Height          =   315
            Left            =   120
            TabIndex        =   52
            Top             =   240
            Width           =   2760
            _ExtentX        =   4868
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
         Begin VB.Label lblApproverDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   570
            TabIndex        =   96
            Top             =   960
            Width           =   315
         End
         Begin VB.Label lblApproverPos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   285
            TabIndex        =   98
            Top             =   630
            Width           =   600
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2790
            TabIndex        =   97
            Top             =   1410
            Width           =   795
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลใบเบิกซ่อมของ"
         Height          =   2955
         Left            =   6840
         TabIndex        =   25
         Top             =   120
         Width           =   4765
         Begin EMS.SmartTextBox txtRepairDescR 
            Height          =   315
            Left            =   1320
            TabIndex        =   27
            Top             =   2140
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdAdd_List_Detail 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   360
            TabIndex        =   28
            Top             =   2520
            Width           =   1185
         End
         Begin VB.CommandButton cmdEdit_List_Detail 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   1800
            TabIndex        =   29
            Top             =   2520
            Width           =   1185
         End
         Begin VB.CommandButton cmdDel_List_Detail 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   3240
            TabIndex        =   30
            Top             =   2520
            Width           =   1185
         End
         Begin GridEX20.GridEX grdData2 
            Height          =   1815
            Left            =   120
            TabIndex        =   26
            Top             =   240
            Width           =   4530
            _ExtentX        =   7990
            _ExtentY        =   3201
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
            FormatStyle(1)  =   "frmEMSSB29.frx":0000
            FormatStyle(2)  =   "frmEMSSB29.frx":015C
            FormatStyle(3)  =   "frmEMSSB29.frx":020C
            FormatStyle(4)  =   "frmEMSSB29.frx":02C0
            FormatStyle(5)  =   "frmEMSSB29.frx":0398
            FormatStyle(6)  =   "frmEMSSB29.frx":0450
            FormatStyle(7)  =   "frmEMSSB29.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB29.frx":0550
         End
         Begin VB.CommandButton cmdCancel_List_Detail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   3240
            TabIndex        =   32
            Top             =   2520
            Width           =   1185
         End
         Begin VB.CommandButton cmdSave_List_Detail 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   1800
            TabIndex        =   31
            Top             =   2520
            Width           =   1185
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   440
            TabIndex        =   124
            Top             =   2160
            Width           =   810
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Height          =   2955
         Left            =   120
         TabIndex        =   12
         Top             =   120
         Width           =   6555
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   1285
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   2520
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         End
         Begin EMS.SmartTextBox txtUnit 
            Height          =   315
            Left            =   2970
            TabIndex        =   19
            Top             =   2520
            Width           =   2145
            _ExtentX        =   3784
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdDel_List 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   5280
            TabIndex        =   22
            Top             =   2520
            Width           =   1185
         End
         Begin VB.CommandButton cmdAdd_List 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   5280
            TabIndex        =   20
            Top             =   1800
            Width           =   1185
         End
         Begin VB.CommandButton cmdOffEq 
            Caption         =   "..."
            Height          =   300
            Left            =   2965
            TabIndex        =   16
            Top             =   2160
            Width           =   300
         End
         Begin EMS.SmartTextBox txtOffEqNo 
            Height          =   315
            Left            =   1285
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1650
            _ExtentX        =   2910
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtOffEqName 
            Height          =   315
            Left            =   3300
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRepair_Desc 
            Height          =   315
            Left            =   1290
            TabIndex        =   14
            Top             =   1800
            Width           =   3825
            _ExtentX        =   6747
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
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
         Begin GridEX20.GridEX grdData1 
            Height          =   1575
            Left            =   60
            TabIndex        =   13
            Top             =   150
            Width           =   6375
            _ExtentX        =   11245
            _ExtentY        =   2778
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
            FormatStyle(1)  =   "frmEMSSB29.frx":0728
            FormatStyle(2)  =   "frmEMSSB29.frx":0884
            FormatStyle(3)  =   "frmEMSSB29.frx":0934
            FormatStyle(4)  =   "frmEMSSB29.frx":09E8
            FormatStyle(5)  =   "frmEMSSB29.frx":0AC0
            FormatStyle(6)  =   "frmEMSSB29.frx":0B78
            FormatStyle(7)  =   "frmEMSSB29.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB29.frx":0C78
         End
         Begin VB.CommandButton cmdSave_List 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   5280
            TabIndex        =   23
            Top             =   1800
            Width           =   1185
         End
         Begin VB.CommandButton cmdEdit_List 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   5280
            TabIndex        =   21
            Top             =   2160
            Width           =   1185
         End
         Begin VB.CommandButton cmdCancel_List 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   5280
            TabIndex        =   24
            Top             =   2160
            Width           =   1185
         End
         Begin VB.Label lblQuantity 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   770
            TabIndex        =   100
            Top             =   2550
            Width           =   495
         End
         Begin VB.Label lblUnit 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   2245
            TabIndex        =   99
            Top             =   2550
            Width           =   675
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   325
            TabIndex        =   87
            Top             =   1830
            Width           =   915
         End
         Begin VB.Label lblSysCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   40
            TabIndex        =   85
            Top             =   2205
            Width           =   1200
         End
      End
      Begin EMS.SmartTextBox txtCreate_User 
         Height          =   315
         Left            =   720
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   5040
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BorderWidth     =   0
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
      Begin EMS.SmartTextBox txtCreate_Date 
         Height          =   315
         Left            =   3780
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   5040
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BorderWidth     =   0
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
      Begin EMS.SmartTextBox txtUpdate_User 
         Height          =   315
         Left            =   6480
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   5040
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BorderWidth     =   0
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
      Begin EMS.SmartTextBox txtUpdate_Date 
         Height          =   315
         Left            =   9720
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   5040
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BorderWidth     =   0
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
         Index           =   1
         Left            =   3240
         TabIndex        =   34
         Top             =   3120
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   8895
         TabIndex        =   37
         Top             =   3120
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblRemark 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   120
         TabIndex        =   110
         Top             =   3540
         Width           =   675
      End
      Begin VB.Label lblInvoice_Date 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบส่งของ"
         Height          =   195
         Left            =   7920
         TabIndex        =   109
         Top             =   3165
         Width           =   960
      End
      Begin VB.Label lblInvoice_No 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบส่งของ"
         Height          =   195
         Left            =   4880
         TabIndex        =   108
         Top             =   3165
         Width           =   975
      End
      Begin VB.Label lblConsign_Date 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ส่ง"
         Height          =   195
         Left            =   2745
         TabIndex        =   107
         Top             =   3165
         Width           =   480
      End
      Begin VB.Label lblConsign_By 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ส่งโดยทาง"
         Height          =   195
         Left            =   120
         TabIndex        =   106
         Top             =   3160
         Width           =   705
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   240
         TabIndex        =   91
         Top             =   5080
         Width           =   435
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   3150
         TabIndex        =   90
         Top             =   5080
         Width           =   645
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8840
         TabIndex        =   89
         Top             =   5080
         Width           =   885
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5760
         TabIndex        =   88
         Top             =   5080
         Width           =   675
      End
   End
   Begin VB.Frame fraService 
      BackColor       =   &H00E8EFE0&
      Height          =   5475
      Left            =   0
      TabIndex        =   60
      Top             =   1200
      Visible         =   0   'False
      Width           =   11700
      Begin VB.Frame Frame1 
         BackColor       =   &H00E8EFE0&
         Caption         =   "บริษัทฯ, ห้างฯ, ร้าน, อู่ หรือโรงงาน"
         Height          =   3735
         Left            =   120
         TabIndex        =   61
         Top             =   240
         Width           =   2655
         Begin EMS.SmartTextBox txtSupplier_Code 
            Height          =   315
            Left            =   120
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   560
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtAddress 
            Height          =   855
            Left            =   120
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   1755
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtPhone 
            Height          =   315
            Left            =   780
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   2760
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtSupplier_Name 
            Height          =   315
            Left            =   120
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   1140
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtFax 
            Height          =   315
            Left            =   780
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   3240
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   210
            TabIndex        =   116
            Top             =   3300
            Width           =   525
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัส"
            Height          =   195
            Left            =   60
            TabIndex        =   115
            Top             =   360
            Width           =   285
         End
         Begin VB.Label Label20 
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            Height          =   300
            Left            =   60
            TabIndex        =   94
            Top             =   960
            Width           =   1635
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "โทรศัพท์"
            Height          =   240
            Left            =   60
            TabIndex        =   93
            Top             =   2820
            Width           =   675
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            Height          =   300
            Left            =   60
            TabIndex        =   92
            Top             =   1560
            Width           =   375
         End
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00E8EFE0&
         Height          =   5220
         Left            =   2880
         TabIndex        =   67
         Top             =   120
         Width           =   8735
         Begin EMS.SmartTextBox txtSumAll 
            Height          =   315
            Left            =   6720
            TabIndex        =   126
            TabStop         =   0   'False
            Top             =   3285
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
         Begin EMS.SmartTextBox txtSumEA 
            Height          =   315
            Left            =   6720
            TabIndex        =   125
            TabStop         =   0   'False
            Top             =   4800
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
         Begin EMS.SmartTextBox txtPrice_S 
            Height          =   315
            Left            =   6720
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   4440
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtUnit_S 
            Height          =   315
            Left            =   4080
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   4440
            Width           =   1335
            _ExtentX        =   2355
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
         Begin EMS.SmartTextBox txtQuantity_S 
            Height          =   315
            Left            =   2160
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   4440
            Width           =   975
            _ExtentX        =   1720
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
         Begin EMS.SmartTextBox txtService_Desc_S 
            Height          =   315
            Left            =   2160
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   4065
            Width           =   6135
            _ExtentX        =   10821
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
         Begin EMS.SmartTextBox txtAsset_Off_Eq_No_S 
            Height          =   315
            Left            =   2160
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   3675
            Width           =   6135
            _ExtentX        =   10821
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
         Begin EMS.SmartTextBox txtOff_Eq_No_S 
            Height          =   315
            Left            =   2160
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   3285
            Width           =   1935
            _ExtentX        =   3413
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
         Begin GridEX20.GridEX grdData3 
            Height          =   3015
            Left            =   75
            TabIndex        =   68
            Top             =   180
            Width           =   8490
            _ExtentX        =   14975
            _ExtentY        =   5318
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
            FormatStyle(1)  =   "frmEMSSB29.frx":0E50
            FormatStyle(2)  =   "frmEMSSB29.frx":0FAC
            FormatStyle(3)  =   "frmEMSSB29.frx":105C
            FormatStyle(4)  =   "frmEMSSB29.frx":1110
            FormatStyle(5)  =   "frmEMSSB29.frx":11E8
            FormatStyle(6)  =   "frmEMSSB29.frx":12A0
            FormatStyle(7)  =   "frmEMSSB29.frx":1380
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB29.frx":13A0
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคารวม"
            Height          =   195
            Left            =   6000
            TabIndex        =   128
            Top             =   4845
            Width           =   630
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคารวมทั้งหมด"
            Height          =   195
            Left            =   5505
            TabIndex        =   127
            Top             =   3360
            Width           =   1125
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อหน่วย"
            Height          =   195
            Left            =   5700
            TabIndex        =   122
            Top             =   4485
            Width           =   960
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   195
            Left            =   3360
            TabIndex        =   121
            Top             =   4485
            Width           =   645
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            Height          =   195
            Left            =   1560
            TabIndex        =   120
            Top             =   4485
            Width           =   495
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            Height          =   195
            Left            =   1245
            TabIndex        =   119
            Top             =   4080
            Width           =   810
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อครุภัณฑ์สำนักงาน"
            Height          =   195
            Left            =   675
            TabIndex        =   118
            Top             =   3720
            Width           =   1410
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขครุภัณฑ์สำนักงาน"
            Height          =   195
            Left            =   240
            TabIndex        =   117
            Top             =   3360
            Width           =   1860
         End
      End
   End
   Begin VB.Label lblRePair_Cost_Desc 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "คิดเงินค่าซ่อมและขนส่ง"
      Height          =   195
      Left            =   3600
      TabIndex        =   105
      Top             =   795
      Width           =   1620
   End
   Begin VB.Label lblConsign_Loc 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "สถานที่ส่งมอบ"
      Height          =   195
      Left            =   4515
      TabIndex        =   104
      Top             =   410
      Width           =   960
   End
   Begin VB.Label lblSection 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "แผนกหรือแขวงการทาง"
      Height          =   195
      Left            =   3840
      TabIndex        =   103
      Top             =   0
      Width           =   1635
   End
   Begin VB.Label lblDepartment 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "กรมหรือเขตการทาง"
      Height          =   195
      Left            =   120
      TabIndex        =   102
      Top             =   0
      Width           =   1380
   End
   Begin VB.Label lblInForm 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียน"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   1080
      TabIndex        =   101
      Top             =   410
      Width           =   390
   End
   Begin VB.Label lblStatus 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "สถานะ -"
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   9720
      TabIndex        =   95
      Top             =   795
      Width           =   555
   End
   Begin VB.Label lblDate0 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ใบเบิกซ่อมของ"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   8655
      TabIndex        =   86
      Top             =   390
      Width           =   1350
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "แล้วเสร็จภายใน"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   6840
      TabIndex        =   84
      Top             =   795
      Width           =   1140
   End
   Begin VB.Label lblf409_no 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เลขที่ใบเบิกซ่อมของ"
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   8610
      TabIndex        =   83
      Top             =   30
      Width           =   1395
   End
End
Attribute VB_Name = "frmEMSSB29"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB29"
Private Const FORM_TITLE = "ข้อมูลใบเบิกซ่อมของ (พ.4-09)"
Private Const SCREEN_ID = "EMSSB29"
Private mSCREEN_NO As String

Private Const TAB_F409_STR As String = "รายละเอียดใบเบิก"
Private Const TAB_SERVICE_STR As String = "รายละเอียดการซ่อม"

Private Const LABEL_DOC_STATUS As String = "สถานะ - "
Private Const LABEL_DOC_STATUS_O As String = "สร้างเอกสาร"
Private Const LABEL_DOC_STATUS_A As String = "อนุมัติ"
Private Const LABEL_DOC_STATUS_P As String = "อยู่ระหว่างการจัดจ้าง"
Private Const LABEL_DOC_STATUS_C As String = "ปิดงาน"


Private blnVisFrame() As Boolean
Private Enum TAB_FORM
   TAB_F409 = 0
   TAB_SERVICE
   C_COUNT
End Enum

Private Enum INDEX_DATE
   C_F409_NO = 0
   C_CONSIGN_BY
   C_INVOICE_NO
   C_REQUEST
   C_REASON
   C_APPROVE
   C_COUNT
End Enum

Private f409_service As clsF409_DAO
Private f409_data As clsF409_DTO

Private mLock As clsLockUI
Private mCArrayD1 As CgrdArray
Private mCArrayD2 As CgrdArray
Private mCArrayS As CgrdArray

Private mCGridExD1 As CGridEX
Private mCGridExD2 As CGridEX
Private mCGridExS As CGridEX

Private mMode As Enum_ScrMode
Private dMode As Enum_ScrMode
Private d2Mode As Enum_ScrMode


Private Sub ClearUI()
On Error GoTo ErrHandle
   Dim i As Integer
   
   Set f409_data = New clsF409_DTO
   Set f409_service = New clsF409_DAO
   mCArrayD1.Clear
   mCArrayD2.Clear
   mCArrayS.Clear
   mCGridExD1.Rebind
   mCGridExD2.Rebind
   mCGridExS.Rebind
   
   txtDepartment.Text = ""
   txtSection.Text = ""
   txtInForm.Text = ""
   txtConsign_Loc.Text = ""
   txtRePair_Cost_Desc.Text = ""
   txtExpect_Date.Text = ""
   cboExpect_Date_Type.listindex = -1
   txtConsign_By.Text = ""
   txtInvoice_No.Text = ""
   txtRemark.Text = ""
   cboRequest_Name.Text = ""
   txtRequest_Position.Text = ""
   cboReason_Name.Text = ""
   txtReason_Position.Text = ""
   cboApproveName.Text = ""
   txtApprovePosition.Text = ""
   
   For i = 0 To INDEX_DATE.C_COUNT - 1
      mskDate(i).Text = gConstMskDate
   Next
   
   chkApprove.value = Unchecked
   
   txtCreate_User.Text = ""
   txtCreate_Date.Text = ""
   txtUpdate_User.Text = ""
   txtUpdate_Date.Text = ""
   
   txtSupplier_Code.Text = ""
   txtSupplier_Name.Text = ""
   txtAddress.Text = ""
   txtPhone.Text = ""
   txtFax.Text = ""
   
   txtOff_Eq_No_S.Text = ""
   txtAsset_Off_Eq_No_S.Text = ""
   txtService_Desc_S.Text = ""
   txtQuantity_S.Text = ""
   txtUnit_S.Text = ""
   txtPrice_S.Text = ""
   txtSumAll.Text = ""
   
   lblStatus.Caption = "สถานะ -"
   
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub


Private Sub ClearUI_Detil()
On Error GoTo ErrHandle
  
   txtRepair_Desc.Text = ""
   txtOffEqNo.Text = ""
   txtOffEqNo.tag = ""
   txtOffEqName.Text = ""
   txtOffEqName.tag = ""
   txtQuantity.Text = ""
   txtUnit.Text = ""
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI_Detil")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI_DetilD2()
On Error GoTo ErrHandle

   txtRepairDescR.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI_DetilD2")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI_DetilSer()
On Error GoTo ErrHandle
  
   txtOff_Eq_No_S.Text = ""
   txtAsset_Off_Eq_No_S.Text = ""
   txtService_Desc_S.Text = ""
   txtQuantity_S.Text = ""
   txtUnit_S.Text = ""
   txtPrice_S.Text = ""
   txtSumEA.Text = ""
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI_DetilSer")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub


Private Sub cboApproveName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If

    txtApprovePosition.Text = ""

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboApproveName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   
   f409_data.SET_APPROVE_POSITION = cboApproveName.Text2
   txtApprovePosition.Text = f409_data.GET_APPROVE_POSITION

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReason_Name_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If

    txtReason_Position.Text = ""

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboReason_Name_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboReason_Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   
   f409_data.SET_REASON_POSITION = cboReason_Name.Text2
   txtReason_Position.Text = f409_data.GET_REASON_POSITION

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReason_Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRequest_Name_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If

    txtRequest_Position.Text = ""

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboRequest_Name_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboRequest_Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   
   f409_data.SET_REQUEST_POSITION = cboRequest_Name.Text2
   txtRequest_Position.Text = f409_data.GET_REQUEST_POSITION

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRequest_Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mskDate(INDEX_DATE.C_APPROVE).Text = gConstMskDate
   Call SetMskDateAppVisible
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetMskDateAppVisible()
   
   If chkApprove.value = Checked Then
      fraApprover.ForeColor = CONST_TEXT_BLUE
      lblApproverPos.ForeColor = CONST_TEXT_BLUE
      lblApproverDate.ForeColor = CONST_TEXT_BLUE
      lblApproverDate.Visible = True
      mskDate(INDEX_DATE.C_APPROVE).Visible = True
      cmdDate(INDEX_DATE.C_APPROVE).Visible = True
   Else
      fraApprover.ForeColor = CONST_TEXT_BLACK
      lblApproverPos.ForeColor = CONST_TEXT_BLACK
      lblApproverDate.ForeColor = CONST_TEXT_BLACK
      lblApproverDate.Visible = False
      mskDate(INDEX_DATE.C_APPROVE).Visible = False
      cmdDate(INDEX_DATE.C_APPROVE).Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_List_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearUI_Detil
   Call SetFocusControl(txtRepair_Desc)
   dMode = Add
   d2Mode = initial
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_List_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long
   
   Call ClearUI_DetilD2
   Call SetFocusControl(txtRepairDescR)
   d2Mode = Add
   Call SetDetailModeD(d2Mode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_List_Detail_Click")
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

   Select Case mMode
      Case Enum_ScrMode.Add
         Call ClearUI
         txtF409_No.Text = ""
         txtF409_No.tag = ""
         Call ClearUI_Detil
         Call ClearUI_DetilD2
         Call ClearUI_DetilSer
             
         mMode = initial
         dMode = initial
         d2Mode = initial
         Call SetMode(Me, mMode)
         Call SetFormMode(mMode)
         Call SetDetailMode(dMode)
         Call SetDetailModeD(d2Mode)
      
         If Not tabMenu.Selected(TAB_FORM.TAB_F409) Then
            Call SetFrameSelect(TAB_FORM.TAB_F409)
         End If
        
        Call SetFocusControl(txtF409_No)
         
      Case Enum_ScrMode.edit
         Call ClearUI
         
         f409_data.SET_F409_ID = txtF409_No.tag
         
         If Not GetF409 Then
            Call ClearUI
            Call ClearUI_Detil
            Call ClearUI_DetilD2
            Call ClearUI_DetilSer
            
            mMode = initial
            dMode = initial
            d2Mode = initial
            Call SetMode(Me, mMode)
            Call SetFormMode(mMode)
            Call SetDetailMode(dMode)
            Call SetDetailModeD(d2Mode)
            
            If Not tabMenu.Selected(TAB_FORM.TAB_F409) Then
               Call SetFrameSelect(TAB_FORM.TAB_F409)
            End If
            
            GoTo BEFORE_EXIT
         End If
         
         Call AfterGetData
         
   End Select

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

Private Sub cmdCancel_List_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   dMode = Ready
   d2Mode = Ready
   
   If mCArrayD1.ItemCount < 1 Then
      Call ClearUI_Detil
   Else
      Call SetUIDetail
      Call SetUIDetailD
   End If

   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_List_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArrayD2.ItemCount < 1 Then
      Call ClearUI_Detil
   Else
      Call SetUIDetailD
   End If
   d2Mode = Ready
   Call SetDetailModeD(d2Mode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_List_Detail_Click")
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
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub cmdDel_List_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Integer
   Dim row As Integer
   
   If mCArrayD1.ItemCount < 1 Then GoTo BEFORE_EXIT
   
   row = grdData1.row
   
   Call f409_data.RemoveDataDetail_ByRow(row)
   
'   mCArrayD1.Remove (grdData1.row)
   
   Call CloneCGridArray(f409_data.GET_F409_ARRAY_D, mCArrayD1)
   Call mCGridExD1.InitObject(grdData1, mCArrayD1, , False)
   
   If mCArrayD1.ItemCount = 0 Then
      Call ClearUI_Detil
   Else
      For i = 1 To mCArrayD1.ItemCount
         mCArrayD1(i, GCOL_F409_D.C_ORDER_NO_D) = i
      Next i
   End If

   mCGridExD1.Rebind
   
 
   If grdData1.Rowcount > 0 Then
      grdData1.row = row
      Call SetUIDetail
      Call SetUIDetailD
   End If
   
   dMode = Ready
   d2Mode = Ready
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_List_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Integer
   Dim row As Integer
   row = grdData2.row
   
   row = grdData2.row
   mCArrayD2.Remove (grdData2.row)
   
   If mCArrayD2.ItemCount = 0 Then
      Call ClearUI_DetilD2
   Else
      For i = 1 To mCArrayD2.ItemCount
         mCArrayD2(i, GCOL_F409_D2.C_ORDER_NO_R) = i
      Next i
   End If

   mCGridExD2.Rebind
   If Not f409_data.SetDataDetailD2(mCArrayD2, grdData1.row - 1) Then GoTo BEFORE_EXIT
   
   If grdData2.Rowcount > 0 Then
      grdData2.row = row
      Call SetUIDetailD
   End If
   
   d2Mode = Ready
   Call SetDetailModeD(d2Mode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_List_Detail_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteF409() Then GoTo BEFORE_EXIT
   
   Call ClearUI
   txtF409_No.Text = ""
   txtF409_No.tag = ""
   Call ClearUI_Detil
   Call ClearUI_DetilD2
   Call ClearUI_DetilSer
             
   mMode = initial
   dMode = initial
   d2Mode = initial
   Call SetMode(Me, mMode)
   Call SetFormMode(mMode)
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)

   If Not tabMenu.Selected(TAB_FORM.TAB_F409) Then
      Call SetFrameSelect(TAB_FORM.TAB_F409)
   End If
   
   Call SetFocusControl(txtF409_No)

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
   
   mMode = edit
   dMode = Ready
   d2Mode = Ready
   Call SetMode(Me, mMode)
   Call SetFormMode(mMode)
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)
'   Call SetEditFlag
   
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

Private Sub cmdEdit_List_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   Call ModifyGridData1
   
   dMode = Ready
   d2Mode = Ready
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_List_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   
   If txtRepairDescR.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รายละเอียดการซ่อม") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtRepairDescR)
      GoTo BEFORE_EXIT
   End If
   
   If mCArrayD2.ItemCount > 0 Then
      For i = 1 To mCArrayD2.ItemCount
         If mCArrayD2(i, GCOL_F409_D2.C_REPAIR_DESC_R) = txtRepairDescR.Text Then
            If i = grdData2.row And d2Mode = Ready Then Exit For
            Call MsgBox(GetMsg(Duplicate_Data, "รายละเอียดการซ่อม") _
                              , vbExclamation _
                              , MSG_TITLE_EXCLAMATION)
            Call SetFocusControl(cmdOffEq)
            GoTo BEFORE_EXIT
         End If
      Next
   End If
   
   Call ModifyGridData2
   
'   dMode = Ready
   d2Mode = Ready
'   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_List_Detail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF409_No_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstF409 Then GoTo BEFORE_EXIT
   If Not GetF409 Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF409_No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOffEq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSSB29_1

   Set frm = New frmEMSSB29_1
   frm.Show vbModal

   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

   txtOffEqName.Text = frm.P_OFF_EQ_NAME
   txtOffEqName.tag = frm.P_RECEIVE_DATE
   txtOffEqNo.tag = frm.P_OFF_EQ_ID
   txtOffEqNo.Text = frm.P_OFF_EQ_NO



BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOffEq_Click")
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
   
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB11

   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB11

   Call Load(frmPrev)

   clsRpt.SET_VSP = frmPrev.mSVSP
   clsRpt.SET_F409_ID = f409_data.GET_F409_ID

   If Not clsRpt.Preview Then GoTo BEFORE_EXIT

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

   If Not Validate Then GoTo BEFORE_EXIT

   Call GetUI

   If Not SaveF409 Then GoTo BEFORE_EXIT

   If Not GetF409() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdSave_List_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   Call ModifyGridData1
   Call ClearUI_Detil
   
   dMode = Add
   d2Mode = initial
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_List_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   
   If txtRepairDescR.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รายละเอียดการซ่อม") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtRepairDescR)
      GoTo BEFORE_EXIT
   End If
   
   If mCArrayD2.ItemCount > 0 Then
      For i = 1 To mCArrayD2.ItemCount
         If mCArrayD2(i, GCOL_F409_D2.C_REPAIR_DESC_R) = txtRepairDescR.Text Then
            If i = grdData2.row And d2Mode = Ready Then Exit For
            Call MsgBox(GetMsg(Duplicate_Data, "รายละเอียดการซ่อม") _
                              , vbExclamation _
                              , MSG_TITLE_EXCLAMATION)
            Call SetFocusControl(cmdOffEq)
            GoTo BEFORE_EXIT
         End If
      Next
   End If
   
   Call ModifyGridData2
   Call ClearUI_DetilD2
   
   
   d2Mode = Add
   Call SetDetailModeD(d2Mode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_List_Detail_Click")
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

   If Not LstF409 Then GoTo BEFORE_EXIT
   If Not GetF409 Then GoTo BEFORE_EXIT
   Call AfterGetData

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

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   Call LoadControl
   Call initGridD1
   Call initGridD2
   Call initGridS
   
   mMode = initial
   dMode = initial
   d2Mode = initial
   Call SetMode(Me, mMode)
   Call SetFormMode(mMode)
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)
   Call SetFrameSelect(TAB_FORM.TAB_F409)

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

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdF409_No.tag = SERVICE_CODE_SEARCH
   cmdPrint.tag = SERVICE_CODE_PRINT
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function


Private Sub SetEnableServiceCode()
On Error GoTo ErrHandle
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   cmdAdd.Enabled = IIf(cmdAdd.Enabled, cBoolTag(cmdAdd.tag), False)
   cmdEdit.Enabled = IIf(cmdEdit.Enabled, cBoolTag(cmdEdit.tag), False)
   cmdDelete.Enabled = IIf(cmdDelete.Enabled, cBoolTag(cmdDelete.tag), False)
   cmdSearch.Enabled = IIf(cmdSearch.Enabled, cBoolTag(cmdSearch.tag), False)
   cmdPrint.Enabled = IIf(cmdPrint.Enabled, cBoolTag(cmdPrint.tag), False)
   cmdF409_No.Enabled = IIf(cmdF409_No.Enabled, cBoolTag(cmdF409_No.tag), False)
      
   If Not mLock Is Nothing Then mLock.LockUI
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub


Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim Index As Integer
   
   Set f409_service = New clsF409_DAO
   Set f409_data = New clsF409_DTO
   
   Set mCArrayD1 = New CgrdArray
   Set mCGridExD1 = New CGridEX
   Set mCArrayD2 = New CgrdArray
   Set mCGridExD2 = New CGridEX
   Set mCArrayS = New CgrdArray
   Set mCGridExS = New CGridEX

   cboRequest_Name.Clone = gCboOfficer
   cboRequest_Name.LockLevel = cbsOffice
   cboRequest_Name.roleName = "ผู้ขอซ่อม"

   cboReason_Name.Clone = gCboOfficer
   cboReason_Name.LockLevel = cbsOffice
   cboReason_Name.roleName = "ผู้เห็นควรให้ซ่อม"
   
   cboApproveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
   cboApproveName.roleName = "ผู้อนุมัติ"
   
   cboExpect_Date_Type.AddItem "วัน"
   cboExpect_Date_Type.AddItem "วันทำการ"
   
   For i = 0 To INDEX_DATE.C_COUNT - 1
    mskDate(i).Text = gConstMskDate
    cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   ReDim blnVisFrame(TAB_FORM.C_COUNT) As Boolean

   Call tabMenu.AddMenu(TAB_F409_STR)
   Call tabMenu.AddMenu(TAB_SERVICE_STR)
   Call tabMenu.ShowMenu

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   
   If Not mCArrayD1 Is Nothing Then Set mCArrayD1 = Nothing
   If Not mCGridExD1 Is Nothing Then Set mCGridExD1 = Nothing
   If Not mCArrayD2 Is Nothing Then Set mCArrayD2 = Nothing
   If Not mCGridExD2 Is Nothing Then Set mCGridExD2 = Nothing
   If Not mCArrayS Is Nothing Then Set mCArrayS = Nothing
   If Not mCGridExS Is Nothing Then Set mCGridExS = Nothing
   If Not f409_data Is Nothing Then Set f409_data = Nothing
   If Not f409_service Is Nothing Then Set f409_service = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call ClearUI
   txtF409_No.Text = ""
   txtF409_No.tag = ""
   Call ClearUI_Detil
   Call ClearUI_DetilD2
   Call ClearUI_DetilSer
   
   mMode = Add
   dMode = Ready
   d2Mode = Ready
   Call SetMode(Me, mMode)
   Call SetFormMode(mMode)
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)
   Call SetFocusControl(txtF409_No)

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

Private Sub cmdExit_Click()
   Call Me.Hide
   RaiseEvent UnloadForm
   Call Unload(Me)
End Sub

Private Sub initGridD1()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 2, jgexAlignRight)
   m_TotalWidth = 14

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 310)
   Call mCArrayD1.init(GCOL_F409_D.C_COUNT)
   Call mCGridExD1.InitObject(grdData1, mCArrayD1, , False)

   mCGridExD1.AutoSortColumn = False
   mCGridExD1.NotColumnResize = True

   mCArrayD1.Clear
   mCGridExD1.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGridD2()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดการซ่อม", 3, jgexAlignLeft)
   m_TotalWidth = 4

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 310)
   Call mCArrayD2.init(GCOL_F409_D2.C_COUNT)
   Call mCGridExD2.InitObject(grdData2, mCArrayD2, , False)

   mCGridExD2.AutoSortColumn = False
   mCGridExD2.NotColumnResize = True

   mCArrayD2.Clear
   mCGridExD2.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGridS()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData3, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำนักงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)

   m_TotalWidth = 18

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth, 310)
   Call mCArrayS.init(GCOL_F409_S.C_COUNT)
   Call mCGridExS.InitObject(grdData3, mCArrayS, , False)

   mCGridExS.AutoSortColumn = False
   mCGridExS.NotColumnResize = True

   mCArrayS.Clear
   mCGridExS.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub SetDetailMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Integer
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnAccept As Boolean
   
   Dim blnHaveData As Boolean
   
   

   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True

      Case Enum_ScrMode.Add
         blnAdd = True

      Case Enum_ScrMode.edit
         blnEdit = True

      Case Enum_ScrMode.Ready
         blnReady = True
         
      Case Enum_ScrMode.accept
         blnAccept = True
   End Select

   If mCArrayD1.ItemCount > 0 Then blnHaveData = True
   
   grdData1.Enabled = Not blnAdd
   cmdAdd_List.Enabled = blnReady
   cmdAdd_List.Visible = blnReady Or blnInit
   cmdSave_List.Visible = blnAdd
   cmdSave_List.Enabled = blnAdd
   cmdCancel_List.Visible = blnAdd
   cmdCancel_List.Enabled = blnAdd
   cmdEdit_List.Visible = blnInit Or blnReady
   cmdEdit_List.Enabled = blnReady And blnHaveData
   cmdDel_List.Visible = blnInit Or blnReady
   cmdDel_List.Enabled = blnReady And blnHaveData

   
   cmdOffEq.Enabled = blnAdd Or (blnReady And blnHaveData)
   
   txtRepair_Desc.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   txtOffEqNo.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   txtQuantity.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   txtUnit.Locked = Not (blnAdd Or (blnReady And blnHaveData))


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailModeD(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Integer
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnAccept As Boolean
   
   Dim blnHaveData As Boolean
   
   Dim blnDMode As Boolean
   
   Dim blnHavedataD1 As Boolean
   

   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True

      Case Enum_ScrMode.Add
         blnAdd = True

      Case Enum_ScrMode.edit
         blnEdit = True

      Case Enum_ScrMode.Ready
         blnReady = True
         
      Case Enum_ScrMode.accept
         blnAccept = True
   End Select
   
   If mCArrayD1.ItemCount > 0 Then
      blnHavedataD1 = True
      If mCArrayD2.ItemCount > 0 Then blnHaveData = True
   End If
   
   If dMode = Ready Then blnDMode = True
   
   grdData2.Enabled = Not blnAdd
   cmdAdd_List_Detail.Enabled = blnReady And blnDMode
   cmdAdd_List_Detail.Visible = blnReady Or blnInit
   cmdEdit_List_Detail.Visible = blnInit Or blnReady
   cmdEdit_List_Detail.Enabled = (blnReady And blnHaveData) And blnDMode
   cmdDel_List_Detail.Visible = blnInit Or blnReady
   cmdDel_List_Detail.Enabled = (blnReady And blnHaveData) And blnDMode
   
   cmdSave_List_Detail.Visible = blnAdd
   cmdSave_List_Detail.Enabled = blnAdd And blnDMode
   cmdCancel_List_Detail.Visible = blnAdd
   cmdCancel_List_Detail.Enabled = (blnAdd And blnDMode) And blnDMode

   txtRepairDescR.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   
   If mMode = Add Or mMode = edit Then
      If dMode <> Add Then
         grdData1.Enabled = IIf(dMode = Add, False, Not blnAdd)
         cmdAdd_List.Enabled = Not blnAdd
         cmdEdit_List.Enabled = blnHavedataD1 And Not blnAdd
         cmdDel_List.Enabled = blnHavedataD1 And Not blnAdd
         cmdSave_List.Enabled = blnHavedataD1 And Not blnAdd
         cmdCancel_List.Enabled = blnHavedataD1 And Not blnAdd
         cmdOffEq.Enabled = blnHavedataD1 And Not blnAdd
         
         txtRepair_Desc.Locked = Not blnHavedataD1 Or blnAdd
         txtUnit.Locked = Not blnHavedataD1 Or blnAdd
      End If
   End If
   
   If dMode = Add Then
      Set mCArrayD2 = Nothing
      Set mCArrayD2 = New CgrdArray
      Call mCArrayD2.init(GCOL_F409_D2.C_COUNT)
      Call mCGridExD2.InitObject(grdData2, mCArrayD2, , False)
      grdData2.Enabled = False
      Call ClearUI_DetilD2
      mCGridExD2.Rebind
   End If
   
 
   
   If mCArrayD1.ItemCount < 1 Then
      mCArrayD2.Clear
      Call ClearUI_DetilD2
      cmdAdd_List_Detail.Enabled = False
      cmdAdd_List_Detail.Visible = True
      cmdEdit_List_Detail.Visible = True
      cmdEdit_List_Detail.Enabled = False
      cmdDel_List_Detail.Visible = True
      cmdDel_List_Detail.Enabled = False
      cmdSave_List_Detail.Visible = False
      cmdSave_List_Detail.Enabled = False
      cmdCancel_List_Detail.Visible = False
      cmdCancel_List_Detail.Enabled = False
      mCGridExD2.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailModeD")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Integer
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnAccept As Boolean
   
   Dim blnHaveData As Boolean

   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True

      Case Enum_ScrMode.Add
         blnAdd = True

      Case Enum_ScrMode.edit
         blnEdit = True

      Case Enum_ScrMode.Ready
         blnReady = True
         
      Case Enum_ScrMode.accept
         blnAccept = True
   End Select

'   If mCArray.ItemCount > 0 Then blnHaveData = True
   
   grdData1.Enabled = True
   grdData2.Enabled = True
   grdData3.Enabled = True
   
   txtF409_No.Locked = blnAccept
   cmdF409_No.Enabled = blnInit Or blnReady
   
   chkApprove.Enabled = blnAdd Or blnEdit
   
   txtDepartment.Locked = Not (blnAdd Or blnEdit)
   txtSection.Locked = Not (blnAdd Or blnEdit)
   txtInForm.Locked = Not (blnAdd Or blnEdit)
   txtConsign_Loc.Locked = Not (blnAdd Or blnEdit)
   txtRePair_Cost_Desc.Locked = Not (blnAdd Or blnEdit)
   txtExpect_Date.Locked = Not (blnAdd Or blnEdit)
   cboExpect_Date_Type.Enabled = blnAdd Or blnEdit
   txtConsign_By.Locked = Not (blnAdd Or blnEdit)
   txtInvoice_No.Locked = Not (blnAdd Or blnEdit)
   txtRemark.Locked = Not (blnAdd Or blnEdit)
   cboRequest_Name.Enabled = blnAdd Or blnEdit
   txtRequest_Position.Locked = Not (blnAdd Or blnEdit)
   cboReason_Name.Enabled = blnAdd Or blnEdit
   txtReason_Position.Locked = Not (blnAdd Or blnEdit)
   cboApproveName.Enabled = blnAdd Or blnEdit
   txtApprovePosition.Locked = Not (blnAdd Or blnEdit)
   
   For i = 0 To INDEX_DATE.C_COUNT - 1
      mskDate(i).Enabled = blnAdd Or blnEdit
      cmdDate(i).Enabled = blnAdd Or blnEdit
   Next
   
   Call SetMskDateAppVisible
   Call SetEnableServiceCode
   
   If f409_data.GET_DOC_STATUS = "P" Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub


Private Sub SetFrameSelect(ByVal selectIndex As TAB_FORM)
On Error GoTo ErrHandle

   Dim i As Integer

   For i = 0 To tabMenu.MenuCount - 1
      blnVisFrame(i) = False
   Next

   blnVisFrame(selectIndex) = True

   fraF409.Visible = blnVisFrame(TAB_FORM.TAB_F409)
   fraService.Visible = blnVisFrame(TAB_FORM.TAB_SERVICE)

   tabMenu.Selected(CInt(selectIndex)) = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFrameSelect")
   Err.Raise gErrhandler.LastErrNo, "SetFrameSelect", gErrhandler.LastErrMsg
End Sub

Private Sub tabMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call SetFrameSelect(Index)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetF409() As Boolean
On Error GoTo ErrHandle

   GetF409 = False
   
   If Not f409_service.GetF409(f409_data) Then GoTo BEFORE_EXIT
   
   GetF409 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF1281")
   Err.Raise gErrhandler.LastErrNo, "GetF1281", gErrhandler.LastErrMsg
End Function

Private Sub txtF409_No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If Not mMode = Ready Then GoTo BEFORE_EXIT
   Call ClearUI
   txtF409_No.tag = ""
   Call ClearUI_Detil
   Call ClearUI_DetilD2
   Call ClearUI_DetilSer
   mMode = initial
   dMode = initial
   d2Mode = initial
   Call SetMode(Me, mMode)
   Call SetFormMode(mMode)
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF409_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF409_No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If mMode <> initial And mMode <> Ready Then GoTo BEFORE_EXIT
    
   If Not CheckKeyPress_Permission(cmdF409_No.tag, vbKeyReturn) Then
      Call SetFocusControl(txtF409_No)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF409_No.Text, lblf409_no.Caption, 1, txtF409_No.maxLength, True, False) Then
      Call SetFocusControl(txtF409_No)
      GoTo BEFORE_EXIT
   End If
   
   f409_data.SET_F409_NO = txtF409_No.Text
   If Not GetF409 Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF409_No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Function LstF409() As Boolean
On Error GoTo ErrHandle
   
   LstF409 = False
   
   Dim frmSrh As frmEMSSB29s
   Set frmSrh = New frmEMSSB29s
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   Call ClearUI
   Call ClearUI_Detil
   Call ClearUI_DetilD2
   Call ClearUI_DetilSer
   
   f409_data.SET_F409_NO = frmSrh.GET_F409_NO
   f409_data.SET_F409_ID = ""
   
   Set frmSrh = Nothing
   
   LstF409 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstTender")
   Err.Raise gErrhandler.LastErrNo, "LstTender", gErrhandler.LastErrMsg
End Function


Private Sub SetUI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim sumall As Double
   Dim pdata() As String
   Dim tmpData() As String
   Dim blnNoData As Boolean
   Dim chkNull As Long
   
      txtF409_No.Text = f409_data.GET_F409_NO
      txtF409_No.tag = f409_data.GET_F409_ID
 
      mskDate(INDEX_DATE.C_F409_NO).Text = ThaiDate(f409_data.GET_F409_DATE, , True)
      txtExpect_Date.Text = f409_data.GET_EXPECT_DATE
      
      If f409_data.GET_EXPECT_DATE_TYPE = "N" Then
         cboExpect_Date_Type.listindex = 0
      ElseIf f409_data.GET_EXPECT_DATE_TYPE = "W" Then
         cboExpect_Date_Type.listindex = 1
      Else
         cboExpect_Date_Type.listindex = -1
      End If
         
      txtDepartment.Text = f409_data.GET_DEPARTMENT
      txtSection.Text = f409_data.GET_SECTION
      txtInForm.Text = f409_data.GET_INFORM
      txtConsign_Loc.Text = f409_data.GET_CONSIGN_LOC
      txtRePair_Cost_Desc.Text = f409_data.GET_REPAIR_COST_DESC

      txtConsign_By.Text = f409_data.GET_CONSIGN_BY
      mskDate(INDEX_DATE.C_CONSIGN_BY).Text = ThaiDate(f409_data.GET_CONSIGN_DATE, , True)
      
      txtInvoice_No.Text = f409_data.GET_INVOICE_NO
      mskDate(INDEX_DATE.C_INVOICE_NO).Text = ThaiDate(f409_data.GET_INVOICE_DATE, , True)
      txtRemark.Text = f409_data.GET_REMARK
      
      cboRequest_Name.Text = f409_data.GET_REQUEST_NAME
      txtRequest_Position.Text = f409_data.GET_REQUEST_POSITION
      mskDate(INDEX_DATE.C_REQUEST).Text = ThaiDate(f409_data.GET_REQUEST_DATE, , True)
      
      cboReason_Name.Text = f409_data.GET_REASON_NAME
      txtReason_Position.Text = f409_data.GET_REASON_POSITION
      mskDate(INDEX_DATE.C_REASON).Text = ThaiDate(f409_data.GET_REASON_DATE, , True)
      
      cboApproveName.Text = f409_data.GET_APPROVE_NAME
      txtApprovePosition.Text = f409_data.GET_APPROVE_POSITION
      
      chkApprove.value = Unchecked
      If f409_data.GET_FLAG_APPROVE = "Y" Then
         chkApprove.value = Checked
      End If
      mskDate(INDEX_DATE.C_APPROVE).Text = ThaiDate(f409_data.GET_APPROVE_DATE, , True)
               
      txtCreate_User.Text = f409_data.GET_CREATE_USER
      txtCreate_Date.Text = ThaiDate(f409_data.GET_CREATE_DATETIME)
      txtUpdate_User.Text = f409_data.GET_UPDATE_USER
      txtUpdate_Date.Text = ThaiDate(f409_data.GET_UPDATE_DATETIME)
      
      txtSupplier_Code.Text = f409_data.GET_SUPPLIER_CODE
      txtSupplier_Name.Text = f409_data.GET_SUPPLIER_NAME
      txtAddress.Text = f409_data.GET_ADDRESS
      txtPhone.Text = f409_data.GET_PHONE
      txtFax.Text = f409_data.GET_FAX

      lblStatus.Caption = "สถานะ " & f409_service.GetDocStatusName(f409_data.GET_DOC_STATUS)
      
      Call CloneCGridArray(f409_data.GET_F409_ARRAY_D, mCArrayD1)
      Call CloneCGridArray(f409_data.GET_F409_ARRAY_S, mCArrayS)
      
      Call mCGridExD1.InitObject(grdData1, mCArrayD1, , False)
      Call mCGridExS.InitObject(grdData3, mCArrayS, , False)
      
      If mCArrayS.ItemCount < 1 Then
         txtSumAll.Text = ""
      Else
         sumall = 0
         chkNull = 0
         For i = 1 To mCArrayS.ItemCount
            If mCArrayS(i, GCOL_F409_S.C_QUANTITY_S) <> "" _
               And mCArrayS(i, GCOL_F409_S.C_PRICE_S) <> "" Then
               sumall = sumall + (CDbl(mCArrayS(i, GCOL_F409_S.C_QUANTITY_S)) * CDbl(mCArrayS(i, GCOL_F409_S.C_PRICE_S)))
            Else
               chkNull = chkNull + 1
            End If
         Next
         If chkNull >= mCArrayS.ItemCount Then
            txtSumAll.Text = ""
         Else
            txtSumAll.Text = Format_Money(CStr(sumall))
         End If
      End If
      
      mCGridExD1.Rebind
      mCGridExS.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUIDetailS()
On Error GoTo ErrHandle
      Dim sumEA As Double
      
      txtOff_Eq_No_S.Text = Trim$(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_OFF_EQ_NO_S))
      txtAsset_Off_Eq_No_S.Text = Trim$(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_ASSET_OFF_EQ_NAME_S))
      txtService_Desc_S.Text = Trim$(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_SERVICE_DESC_S))
      txtQuantity_S.Text = Trim$(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_QUANTITY_S))
      txtUnit_S.Text = Trim$(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_UNIT_S))
      txtPrice_S.Text = Trim$(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_PRICE_S))
      
      If mCArrayS.ItemCount < 1 Then
         txtSumEA.Text = ""
      Else
         sumEA = 0
         If mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_QUANTITY_S) <> "" _
            And mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_PRICE_S) <> "" Then
            sumEA = CDbl(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_QUANTITY_S)) _
                  * CDbl(mCArrayS.data(grdData3.rowIndex(grdData3.row), GCOL_F409_S.C_PRICE_S))
            txtSumEA.Text = Format_Money(CStr(sumEA))
         Else
             txtSumEA.Text = ""
         End If

      End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUIDetailS")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUIDetail()
On Error GoTo ErrHandle
      
      If mCArrayD1.ItemCount < 1 Then GoTo BEFORE_EXIT
      If dMode <> Add Then
         txtRepair_Desc.Text = Trim$(mCArrayD1.data(grdData1.rowIndex(grdData1.row), GCOL_F409_D.C_REPAIR_DESC_D))
         txtOffEqNo.Text = Trim$(mCArrayD1.data(grdData1.rowIndex(grdData1.row), GCOL_F409_D.C_OFF_EQ_NO))
         txtOffEqNo.tag = Trim$(mCArrayD1.data(grdData1.rowIndex(grdData1.row), GCOL_F409_D.C_OFF_EQ_ID))
         txtOffEqName.Text = Trim$(mCArrayD1.data(grdData1.rowIndex(grdData1.row), GCOL_F409_D.C_ASSET_OFF_EQ_NAME))
         txtOffEqName.tag = Trim$(mCArrayD1.data(grdData1.rowIndex(grdData1.row), GCOL_F409_D.C_RECEIVE_DATE))
         txtQuantity.Text = Trim$(mCArrayD1.data(grdData1.rowIndex(grdData1.row), GCOL_F409_D.C_QUANTITY))
         txtUnit.Text = Trim$(mCArrayD1.data(grdData1.rowIndex(grdData1.row), GCOL_F409_D.C_REMARK_D))
      End If
      If grdData1.row < 1 Then GoTo BEFORE_EXIT
      If Not f409_data.GetDataDetailD2(mCArrayD2, (grdData1.rowIndex(grdData1.row) - 1)) Then GoTo BEFORE_EXIT
      Call mCGridExD2.InitObject(grdData2, mCArrayD2, , False)
      mCGridExD2.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUIDetail")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUIDetailD()
On Error GoTo ErrHandle

      If mCArrayD2.ItemCount < 1 Then
         ClearUI_DetilD2
      Else
         txtRepairDescR.Text = Trim$(mCArrayD2.data(grdData2.rowIndex(grdData2.row), GCOL_F409_D2.C_REPAIR_DESC_R))
      End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUIDetailD")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub


Private Sub AfterGetData()
On Error GoTo ErrHandle
   
   mMode = Ready
   dMode = initial
   d2Mode = initial
     
   Call SetUI
   Call SetUIDetail
   Call SetUIDetailS
   Call SetUIDetailD
   Call SetMode(Me, mMode)
   Call SetFormMode(mMode)
   Call SetDetailMode(dMode)
   Call SetDetailModeD(d2Mode)
   Call SetFocusControl(txtF409_No)
   

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "AfterGetData")
    Err.Raise gErrhandler.LastErrNo, "AfterGetData", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusControl(frmUI As control)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton And _
      Not TypeOf frmUI Is ComboBox Then GoTo BEFORE_EXIT
      
   If Not mLock Is Nothing Then mLock.UnlockUI
   If frmUI.Visible And frmUI.Enabled Then
      frmUI.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub


Private Function GetDayType(Index As Long) As String
On Error GoTo ErrHandle
   Dim i As Integer
   i = cboExpect_Date_Type.listindex
   Select Case i
      Case 0
         GetDayType = "N"
      Case 1
         GetDayType = "W"
      Case Else
         GetDayType = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Function


Private Function Validate() As Boolean
On Error GoTo ErrHandle
    
   Validate = False
   
   Dim clsValidate As clsValidateCboOfficer
   Dim mCArrayTmp() As CgrdArray
      
   Dim i As Integer
   Dim refDoc As String
   
   If Not AccValidate_Lengh(txtF409_No.Text, lblf409_no.Caption, 1, txtF409_No.maxLength, True, True) Then
      Call SetFocusControl(txtF409_No)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(INDEX_DATE.C_F409_NO).Text, "วันที่ ใบเบิกซ่อมของ", True, True) Then
      Call SetFocusControl(mskDate(INDEX_DATE.C_F409_NO))
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtInForm.Text, lblInForm.Caption, 1, txtInForm.maxLength, True, True) Then
      Call SetFocusControl(txtInForm)
      GoTo BEFORE_EXIT
   End If
   
   If txtExpect_Date.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, "แล้วเสร็จภายใน") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtExpect_Date)
      GoTo BEFORE_EXIT
   End If
   
   If cboExpect_Date_Type.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, "ประเภทวัน") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(cboExpect_Date_Type)
      GoTo BEFORE_EXIT
   End If
   
   
   
   If cboRequest_Name.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, "ชื่อผู้ขอซ่อม") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(cboRequest_Name)
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = New clsValidateCboOfficer
   If Not clsValidate.AddCombo(cboRequest_Name, True) Then
         Call SetFocusControl(cboRequest_Name)
         GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRequest_Position.Text, "ตำแหน่ง ผู้ขอซ่อม", 1, txtRequest_Position.maxLength, True, True) Then
      Call SetFocusControl(txtRequest_Position)
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(INDEX_DATE.C_REQUEST).Text, "วันที่ ผู้ขอซ่อม", True, True) Then
      Call SetFocusControl(mskDate(INDEX_DATE.C_REQUEST))
      GoTo BEFORE_EXIT
   End If
   If DateCompare(mskDate(INDEX_DATE.C_F409_NO).Text, mskDate(INDEX_DATE.C_REQUEST).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ผู้ขอซ่อม", " " & "วันที่ผู้ขอซ่อม " & "ต้องไม่น้อยกว่า" & " วันที่ใบเบิกซ่อมของ"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
   End If
   
   If cboReason_Name.Text <> "" Then
      If Not clsValidate.AddCombo(cboReason_Name, True) Then
         Call SetFocusControl(cboReason_Name)
         GoTo BEFORE_EXIT
      End If
      If Not AccValidate_Lengh(txtReason_Position.Text, "ตำแหน่ง ผู้เห็นสมควรให้ซ่อม", 1, txtReason_Position.maxLength, True, True) Then
         Call SetFocusControl(txtReason_Position)
         GoTo BEFORE_EXIT
      End If
      If Not AccValidate_Date(mskDate(INDEX_DATE.C_REASON).Text, "วันที่ ผู้เห็นสมควรให้ซ่อม", True, True) Then
         Call SetFocusControl(mskDate(INDEX_DATE.C_REASON))
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(txtReason_Position.Text) <> "" Then
         Call MsgBox(GetMsg(Missing_Data, "ชื่อ ผู้เห็นสมควรให้ซ่อม") _
                           , vbExclamation _
                           , MSG_TITLE_EXCLAMATION)
         Call SetFocusControl(cboReason_Name)
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If chkApprove.value = Checked Or txtApprovePosition.Text <> "" Then
      If cboApproveName.Text = "" Then
         Call MsgBox(GetMsg(Missing_Data, "ชื่อผู้อนุมัติ") _
                           , vbExclamation _
                           , MSG_TITLE_EXCLAMATION)
         Call SetFocusControl(cboApproveName)
         GoTo BEFORE_EXIT
      End If
   End If
   If cboApproveName.Text <> "" Then
      If Not clsValidate.AddCombo(cboApproveName, True) Then
         Call SetFocusControl(cboApproveName)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtApprovePosition.Text, "ตำแหน่ง ผู้อนุมัติ", 1, txtApprovePosition.maxLength, IIf(chkApprove.value = Checked Or cboApproveName.Text <> "", True, False), True) Then
      Call SetFocusControl(txtApprovePosition)
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate(INDEX_DATE.C_APPROVE).Text, "วันที่ อนุมัติ", IIf(chkApprove.value = Checked, True, False), True) Then
         Call SetFocusControl(mskDate(INDEX_DATE.C_APPROVE))
         GoTo BEFORE_EXIT
   Else
      If mskDate(INDEX_DATE.C_APPROVE).Text <> gConstMskDate Then
         If DateCompare(mskDate(INDEX_DATE.C_F409_NO).Text, mskDate(INDEX_DATE.C_APPROVE).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ อนุมัติ", " " & "วันที่ อนุมัติ " & "ต้องไม่น้อยกว่า" & " วันที่ใบเบิกซ่อมของ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Call SetFocusControl(mskDate(INDEX_DATE.C_APPROVE))
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If mskDate(INDEX_DATE.C_CONSIGN_BY).Text <> gConstMskDate Then
      If Not AccValidate_Date(mskDate(INDEX_DATE.C_CONSIGN_BY).Text, "วันที่ ส่ง", False, True) Then
         Call SetFocusControl(mskDate(INDEX_DATE.C_CONSIGN_BY))
         GoTo BEFORE_EXIT
      End If
      If DateCompare(mskDate(INDEX_DATE.C_F409_NO).Text, mskDate(INDEX_DATE.C_CONSIGN_BY).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ส่ง", " " & "วันที่ส่ง " & "ต้องไม่น้อยกว่า" & " วันที่ใบเบิกซ่อมของ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Call SetFocusControl(mskDate(INDEX_DATE.C_CONSIGN_BY))
            GoTo BEFORE_EXIT
      End If
   End If
     
   If mskDate(INDEX_DATE.C_INVOICE_NO).Text <> gConstMskDate Then
      If Not AccValidate_Date(mskDate(INDEX_DATE.C_INVOICE_NO).Text, "วันที่ ใบส่งของ", False, True) Then
         Call SetFocusControl(mskDate(INDEX_DATE.C_INVOICE_NO))
         GoTo BEFORE_EXIT
      End If
      If DateCompare(mskDate(INDEX_DATE.C_F409_NO).Text, mskDate(INDEX_DATE.C_INVOICE_NO).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ใบส่งของ", " " & "วันที่ใบส่งของ " & "ต้องไม่น้อยกว่า" & " วันที่ใบเบิกซ่อมของ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Call SetFocusControl(mskDate(INDEX_DATE.C_INVOICE_NO))
            GoTo BEFORE_EXIT
      End If
   End If
   
   
   If mskDate(INDEX_DATE.C_REASON).Text <> gConstMskDate Then
      If cboReason_Name.Text = "" Then
         Call MsgBox(GetMsg(Missing_Data, "ชื่อ ผู้เห็นสมควรให้ซ่อม") _
                           , vbExclamation _
                           , MSG_TITLE_EXCLAMATION)
         Call SetFocusControl(cboReason_Name)
         GoTo BEFORE_EXIT
      End If
      If txtReason_Position.Text = "" Then
         Call MsgBox(GetMsg(Missing_Data, "ตำแหน่ง ผู้เห็นสมควรให้ซ่อม") _
                           , vbExclamation _
                           , txtReason_Position)
         Call SetFocusControl(txtReason_Position)
         GoTo BEFORE_EXIT
      End If
      If Not AccValidate_Date(mskDate(INDEX_DATE.C_REASON).Text, "วันที่ ผู้เห็นสมควรจัดซ่อม", False, True) Then
         Call SetFocusControl(mskDate(INDEX_DATE.C_REASON))
         GoTo BEFORE_EXIT
      End If
      If DateCompare(mskDate(INDEX_DATE.C_F409_NO).Text, mskDate(INDEX_DATE.C_REASON).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ผู้เห็นสมควรจัดซ่อม", " " & "วันที่ผู้เห็นสมควรจัดซ่อม " & "ต้องไม่น้อยกว่า" & " วันที่วันที่ใบเบิกซ่อมของ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Call SetFocusControl(mskDate(INDEX_DATE.C_REASON))
            GoTo BEFORE_EXIT
      End If
   End If
   
   If Not clsValidate.Validate Then
      GoTo BEFORE_EXIT
   End If
 
   If mCArrayD1.ItemCount < 0 Then
      Call MsgBox(GetMsg(Missing_Data, "รายการสิ่งของที่จะซ่อม") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(cmdAdd_List)
      GoTo BEFORE_EXIT
   End If
   
   
   For i = 1 To mCArrayD1.ItemCount
      

         If DateCompare(mCArrayD1(i, GCOL_F409_D.C_RECEIVE_DATE), mskDate(INDEX_DATE.C_F409_NO).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ใบเบิกซ่อมของ", " " & "วันที่ใบเบิกซ่อมของ " & "ต้องไม่น้อยกว่า" & " วันที่รับครุภัณฑ์สำนักงาน รายการที่ " & i), vbExclamation, MSG_TITLE_EXCLAMATION
            grdData1.row = i
            Call SetFocusControl(mskDate(INDEX_DATE.C_F409_NO))
            GoTo BEFORE_EXIT
         End If
         
     
         If DateCompare(mCArrayD1(i, GCOL_F409_D.C_RECEIVE_DATE), mskDate(INDEX_DATE.C_REQUEST).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ผู้ขอซ่อม", " " & "วันที่ผู้ขอซ่อม " & "ต้องไม่น้อยกว่า" & " วันที่รับครุภัณฑ์สำนักงาน รายการที่ " & i), vbExclamation, MSG_TITLE_EXCLAMATION
            grdData1.row = i
            Call SetFocusControl(mskDate(INDEX_DATE.C_REQUEST))
            GoTo BEFORE_EXIT
         End If
         
         
         If mskDate(INDEX_DATE.C_APPROVE).Text <> gConstMskDate Then
            If DateCompare(mCArrayD1(i, GCOL_F409_D.C_RECEIVE_DATE), mskDate(INDEX_DATE.C_APPROVE).Text) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ผู้อนุมัติ", " " & "วันที่ผู้อนุมัติ " & "ต้องไม่น้อยกว่า" & " วันที่รับครุภัณฑ์สำนักงาน รายการที่ " & i), vbExclamation, MSG_TITLE_EXCLAMATION
               grdData1.row = i
               Call SetFocusControl(mskDate(INDEX_DATE.C_APPROVE))
               GoTo BEFORE_EXIT
            End If
         End If
         
         
         
         
         
         If mskDate(INDEX_DATE.C_CONSIGN_BY).Text <> gConstMskDate Then
            If DateCompare(mCArrayD1(i, GCOL_F409_D.C_RECEIVE_DATE), mskDate(INDEX_DATE.C_CONSIGN_BY).Text) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ส่ง", " " & "วันที่ส่ง " & "ต้องไม่น้อยกว่า" & " วันที่รับครุภัณฑ์สำนักงาน รายการที่ " & i), vbExclamation, MSG_TITLE_EXCLAMATION
               grdData1.row = i
               Call SetFocusControl(mskDate(INDEX_DATE.C_CONSIGN_BY))
               GoTo BEFORE_EXIT
            End If
         End If
         
         
         
         If mskDate(INDEX_DATE.C_INVOICE_NO).Text <> gConstMskDate Then
            If DateCompare(mCArrayD1(i, GCOL_F409_D.C_RECEIVE_DATE), mskDate(INDEX_DATE.C_INVOICE_NO).Text) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ใบส่งของ", " " & "วันที่ใบส่งของ " & "ต้องไม่น้อยกว่า" & " วันที่รับครุภัณฑ์สำนักงาน รายการที่ " & i), vbExclamation, MSG_TITLE_EXCLAMATION
               grdData1.row = i
               Call SetFocusControl(mskDate(INDEX_DATE.C_INVOICE_NO))
               GoTo BEFORE_EXIT
            End If
         End If
            
         If mskDate(INDEX_DATE.C_REASON).Text <> gConstMskDate Then
            If DateCompare(mCArrayD1(i, GCOL_F409_D.C_RECEIVE_DATE), mskDate(INDEX_DATE.C_REASON).Text) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ผู้เห็นสมควรจัดซ่อม", " " & "วันที่ผู้เห็นสมควรจัดซ่อม " & "ต้องไม่น้อยกว่า" & " วันที่รับครุภัณฑ์สำนักงาน รายการที่ " & i), vbExclamation, MSG_TITLE_EXCLAMATION
               grdData1.row = i
               Call SetFocusControl(mskDate(INDEX_DATE.C_REASON))
               GoTo BEFORE_EXIT
            End If
         End If
         
         
         If mCArrayD1.ItemCount = 1 Then Exit For
         
         If i <> mCArrayD1.ItemCount Then
            If mCArrayD1(i, GCOL_F409_D.C_OFF_EQ_ID) = mCArrayD1(i + 1, GCOL_F409_D.C_OFF_EQ_ID) Then
                        Call MsgBox(GetMsg(Duplicate_Data, "หมายเลขครุภัณฑ์สำนักงาน" & Format_Number(i + 1, 0)) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
                        Call SetFocusControl(cmdOffEq)
                        GoTo BEFORE_EXIT
            End If
         Else
            If mCArrayD1(i, GCOL_F409_D.C_OFF_EQ_ID) = mCArrayD1(1, GCOL_F409_D.C_OFF_EQ_ID) Then
                        Call MsgBox(GetMsg(Duplicate_Data, "หมายเลขครุภัณฑ์สำนักงาน" & Format_Number(i + 1, 0)) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
                        Call SetFocusControl(cmdOffEq)
                        GoTo BEFORE_EXIT
            End If
         End If
   Next
    
   mCArrayTmp = f409_data.GET_F409_ARRAY_D2
   For i = 0 To UBound(mCArrayTmp) - 1
      If mCArrayTmp(i).ItemCount < 1 Then
            Call MsgBox(GetMsg(Missing_Data, "รายละเอียดการซ่อม") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
'            grdData1.row = i + 1
'            dMode = Ready
'            d2Mode = Ready
'            Call SetUIDetail
'            Call SetUIDetailD
'            Call SetDetailMode(dMode)
'            Call SetDetailModeD(d2Mode)
'            Call SetFocusControl(cmdAdd_List_Detail)
            GoTo BEFORE_EXIT
      End If
   Next
      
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
      
   Dim i As Integer

   If Not AccValidate_Lengh(txtRepair_Desc.Text, "รายละเอียด", 1, txtRepair_Desc.maxLength, True, True) Then
      Call SetFocusControl(txtRepair_Desc)
      GoTo BEFORE_EXIT
   End If
   
   If txtOffEqNo.tag = "" Then
      Call MsgBox(GetMsg(Missing_Data, "หมายเลขครุภัณฑ์สำนักงาน") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtOffEqNo)
      GoTo BEFORE_EXIT
   End If
   
   If mCArrayD1.ItemCount > 0 Then
      For i = 1 To mCArrayD1.ItemCount
         If mCArrayD1(i, GCOL_F409_D.C_OFF_EQ_ID) = txtOffEqNo.tag Then
            If i = grdData1.row And dMode = Ready Then Exit For
            Call MsgBox(GetMsg(Duplicate_Data, "หมายเลขครุภัณฑ์สำนักงาน") _
                              , vbExclamation _
                              , MSG_TITLE_EXCLAMATION)
            Call SetFocusControl(cmdOffEq)
            GoTo BEFORE_EXIT
         End If
      Next
   End If

   
   txtQuantity.Text = "1"
      
   ValidateDetail = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function


Private Sub grdData1_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCArrayD1.ItemCount < 1 Then GoTo BEFORE_EXIT
'   If dMode <> Add Then
      Call SetUIDetail
'   End If
      Call SetUIDetailD
      If mMode = Add Or mMode = edit Then
         d2Mode = Ready
      Else
         d2Mode = initial
      End If
      Call SetDetailModeD(d2Mode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If

   If mCArrayD1.ItemCount < 1 Then GoTo BEFORE_EXIT

      Call SetUIDetail
      Call SetUIDetailD
      If mMode = Add Or mMode = edit Then
         d2Mode = Ready
      Else
         d2Mode = initial
      End If
      Call SetDetailModeD(d2Mode)
BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData2_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCArrayD2.ItemCount < 1 Then GoTo BEFORE_EXIT
   If dMode <> Add Then
      Call SetUIDetailD
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If dMode <> Add Then
      Call SetUIDetailD
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData3_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCArrayS.ItemCount < 1 Then GoTo BEFORE_EXIT
   If dMode <> Add Then
      Call SetUIDetailS

   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_Click3")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData3_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If dMode <> Add Then
      Call SetUIDetail
      Call SetUIDetailD
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData3_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   If f409_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim pdata() As String
   
      f409_data.SET_F409_NO = txtF409_No.Text
      f409_data.SET_F409_ID = txtF409_No.tag

      f409_data.SET_F409_DATE = DateDMY2YMD(mskDate(INDEX_DATE.C_F409_NO).Text)
      f409_data.SET_EXPECT_DATE = txtExpect_Date.Text
      
      f409_data.SET_EXPECT_DATE_TYPE = GetDayType(cboExpect_Date_Type.listindex)
         
      f409_data.SET_DEPARTMENT = txtDepartment.Text
      f409_data.SET_SECTION = txtSection.Text
      f409_data.SET_INFORM = txtInForm.Text
      f409_data.SET_CONSIGN_LOC = txtConsign_Loc.Text
      f409_data.SET_REPAIR_COST_DESC = txtRePair_Cost_Desc.Text

      f409_data.SET_CONSIGN_BY = txtConsign_By.Text
      f409_data.SET_CONSIGN_DATE = DateDMY2YMD(mskDate(INDEX_DATE.C_CONSIGN_BY).Text)
      
      f409_data.SET_INVOICE_NO = txtInvoice_No.Text
      f409_data.SET_INVOICE_DATE = DateDMY2YMD(mskDate(INDEX_DATE.C_INVOICE_NO).Text)
      f409_data.SET_REMARK = txtRemark.Text
      
      f409_data.SET_REQUEST_NAME = cboRequest_Name.Text
      f409_data.SET_REQUEST_POSITION = txtRequest_Position.Text
      f409_data.SET_REQUEST_DATE = DateDMY2YMD(mskDate(INDEX_DATE.C_REQUEST).Text)
      
      f409_data.SET_REASON_NAME = cboReason_Name.Text
      f409_data.SET_REASON_POSITION = txtReason_Position.Text
      f409_data.SET_REASON_DATE = DateDMY2YMD(mskDate(INDEX_DATE.C_REASON).Text)
      
      f409_data.SET_APPROVE_NAME = cboApproveName.Text
      f409_data.SET_APPROVE_POSITION = txtApprovePosition.Text
      
      f409_data.SET_FLAG_APPROVE = "N"
      If chkApprove.value = Checked Then
         f409_data.SET_FLAG_APPROVE = "Y"
      End If
      f409_data.SET_APPROVE_DATE = DateDMY2YMD(mskDate(INDEX_DATE.C_APPROVE).Text)

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub


Private Function DeleteF409() As Boolean
On Error GoTo ErrHandle
    
   DeleteF409 = False
    
   If Not f409_service.DelF409(f409_data) Then GoTo BEFORE_EXIT

   DeleteF409 = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF409")
   Err.Raise gErrhandler.LastErrNo, "DeleteF1281", gErrhandler.LastErrMsg
End Function


Private Function SaveF409() As Boolean
On Error GoTo ErrHandle
    
    SaveF409 = False
        
        Select Case mMode
            Case Enum_ScrMode.Add
               If Not f409_service.InsF409(f409_data) Then GoTo BEFORE_EXIT
            
            Case Enum_ScrMode.edit
               If Not f409_service.UpdF409(f409_data) Then GoTo BEFORE_EXIT
'            Case Enum_ScrMode.accept
'               If Not ApprF409(REQ_APPROVE) Then GoTo BEFORE_EXIT
        End Select

    SaveF409 = True
    
BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SaveF1281")
    Err.Raise gErrhandler.LastErrNo, "SaveF1281", gErrhandler.LastErrMsg
End Function


Private Sub ModifyGridData1()
On Error GoTo ErrHandle
   
   Dim rowSelect As Integer
   
   Select Case dMode
      Case Enum_ScrMode.Add
         Dim pdata(GCOL_F409_D.C_COUNT) As String
         pdata(GCOL_F409_D.C_REPAIR_DESC_D) = txtRepair_Desc.Text
         pdata(GCOL_F409_D.C_OFF_EQ_NO) = txtOffEqNo.Text
         pdata(GCOL_F409_D.C_OFF_EQ_ID) = txtOffEqNo.tag
         pdata(GCOL_F409_D.C_ASSET_OFF_EQ_NAME) = txtOffEqName.Text
         pdata(GCOL_F409_D.C_RECEIVE_DATE) = txtOffEqName.tag
         pdata(GCOL_F409_D.C_QUANTITY) = txtQuantity.Text
         pdata(GCOL_F409_D.C_REMARK_D) = txtUnit.Text
         pdata(GCOL_F409_D.C_ORDER_NO_D) = FormatNumber(mCArrayD1.ItemCount + 1, 0)
         
         If Not mCArrayD1.Add(pdata) Then GoTo BEFORE_EXIT
         
         f409_data.SET_F409_ARRAY_D = mCArrayD1
         
         rowSelect = mCArrayD1.ItemCount
         
      Case Else
         If grdData1.row = 0 Or mCArrayD1.ItemCount = 0 Then GoTo BEFORE_EXIT
      
         rowSelect = grdData1.row
         
         mCArrayD1(grdData1.row, GCOL_F409_D.C_REPAIR_DESC_D) = txtRepair_Desc.Text
         mCArrayD1(grdData1.row, GCOL_F409_D.C_OFF_EQ_NO) = txtOffEqNo.Text
         mCArrayD1(grdData1.row, GCOL_F409_D.C_OFF_EQ_ID) = txtOffEqNo.tag
         mCArrayD1(grdData1.row, GCOL_F409_D.C_ASSET_OFF_EQ_NAME) = txtOffEqName.Text
         mCArrayD1(grdData1.row, GCOL_F409_D.C_RECEIVE_DATE) = txtOffEqName.tag
         mCArrayD1(grdData1.row, GCOL_F409_D.C_QUANTITY) = txtQuantity.Text
         mCArrayD1(grdData1.row, GCOL_F409_D.C_REMARK_D) = txtUnit.Text
         mCArrayD1(grdData1.row, GCOL_F409_D.C_ORDER_NO_D) = FormatNumber(rowSelect, 0)
         
         Call f409_data.SetDataDetail_ByCol(txtRepair_Desc.Text, grdData1.row, GCOL_F409_D.C_REPAIR_DESC_D)
         Call f409_data.SetDataDetail_ByCol(txtOffEqNo.Text, grdData1.row, GCOL_F409_D.C_OFF_EQ_NO)
         Call f409_data.SetDataDetail_ByCol(txtOffEqNo.tag, grdData1.row, GCOL_F409_D.C_OFF_EQ_ID)
         Call f409_data.SetDataDetail_ByCol(txtOffEqName.Text, grdData1.row, GCOL_F409_D.C_ASSET_OFF_EQ_NAME)
         Call f409_data.SetDataDetail_ByCol(txtOffEqName.tag, grdData1.row, GCOL_F409_D.C_RECEIVE_DATE)
         Call f409_data.SetDataDetail_ByCol(txtQuantity.Text, grdData1.row, GCOL_F409_D.C_QUANTITY)
         Call f409_data.SetDataDetail_ByCol(txtUnit.Text, grdData1.row, GCOL_F409_D.C_REMARK_D)
         Call f409_data.SetDataDetail_ByCol(FormatNumber(rowSelect, 0), grdData1.row, GCOL_F409_D.C_ORDER_NO_D)
         
         mCGridExD1.RefreshRowIndex (grdData1.row)
   End Select

   mCGridExD1.Rebind
   grdData1.row = rowSelect

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridData1")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridData", gErrhandler.LastErrMsg
End Sub


Private Sub ModifyGridData2()
On Error GoTo ErrHandle
   
   Dim rowSelect As Integer
   Select Case d2Mode
      Case Enum_ScrMode.Add
         Dim pdata(GCOL_F409_D2.C_COUNT) As String
         
         pdata(GCOL_F409_D2.C_REPAIR_DESC_R) = txtRepairDescR.Text
         pdata(GCOL_F409_D2.C_ORDER_NO_R) = FormatNumber(mCArrayD2.ItemCount + 1, 0)
         
         If Not mCArrayD2.Add(pdata) Then GoTo BEFORE_EXIT
         
         If Not f409_data.SetDataDetailD2(mCArrayD2, grdData1.row - 1) Then GoTo BEFORE_EXIT
         
         rowSelect = mCArrayD2.ItemCount
                 
      Case Else
         If grdData2.row = 0 Or mCArrayD2.ItemCount = 0 Then GoTo BEFORE_EXIT
      
         rowSelect = grdData2.row
         
         mCArrayD2(grdData2.row, GCOL_F409_D2.C_REPAIR_DESC_R) = txtRepairDescR.Text
         mCArrayD2(grdData2.row, GCOL_F409_D2.C_ORDER_NO_R) = FormatNumber(rowSelect, 0)
         
         If Not f409_data.SetDataDetailD2(mCArrayD2, grdData1.row - 1) Then GoTo BEFORE_EXIT
         
         mCGridExD2.RefreshRowIndex (grdData2.row)
   End Select
  
   mCGridExD2.Rebind
   grdData2.row = rowSelect

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridData2")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridData", gErrhandler.LastErrMsg
End Sub
