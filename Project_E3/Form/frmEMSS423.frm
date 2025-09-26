VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS423 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "พ.1-26 เข้า"
   ClientHeight    =   6900
   ClientLeft      =   825
   ClientTop       =   2175
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fra2 
      BackColor       =   &H00E8EFE0&
      Height          =   5535
      Left            =   0
      TabIndex        =   76
      Top             =   1020
      Visible         =   0   'False
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ลงชื่อ หน.ควบคุม"
         Height          =   975
         Left            =   120
         TabIndex        =   95
         Top             =   2490
         Width           =   2655
         Begin VB.CommandButton cmdRepair_Boss_Date 
            Height          =   300
            Left            =   2220
            Style           =   1  'Graphical
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   600
            Width           =   300
         End
         Begin MSMask.MaskEdBox mskRepair_Boss_Date 
            Height          =   300
            Left            =   1020
            TabIndex        =   43
            Top             =   600
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboRepairBossName 
            Height          =   315
            Left            =   90
            TabIndex        =   146
            Top             =   210
            Width           =   2460
            _ExtentX        =   4339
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
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Left            =   480
            TabIndex        =   96
            Top             =   600
            Width           =   495
         End
      End
      Begin VB.CommandButton cmdEdit2 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   120
         TabIndex        =   65
         Top             =   5190
         Width           =   1100
      End
      Begin VB.CommandButton cmdSave2 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9060
         TabIndex        =   66
         Top             =   5160
         Width           =   1100
      End
      Begin VB.CommandButton cmdCancel2 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10200
         TabIndex        =   67
         Top             =   5160
         Width           =   1100
      End
      Begin VB.CheckBox chkClose_Job 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ปิดงาน"
         Height          =   195
         Left            =   120
         TabIndex        =   45
         Top             =   3540
         Width           =   795
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E8EFE0&
         Caption         =   "บริษัทฯ, ห้างฯ, ร้าน, อู่ หรือโรงงาน"
         Height          =   2415
         Left            =   120
         TabIndex        =   92
         Top             =   60
         Width           =   2655
         Begin EMS.SmartTextBox txtCompany_name 
            Height          =   315
            Left            =   120
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   240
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
         Begin EMS.SmartTextBox txtCompany_Addr 
            Height          =   615
            Left            =   120
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   780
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
         Begin EMS.SmartTextBox txtCompany_Tel 
            Height          =   315
            Left            =   780
            TabIndex        =   42
            Top             =   2040
            Width           =   1755
            _ExtentX        =   3096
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
         Begin EMS.SmartTextBox txtCompany_Mgr 
            Height          =   315
            Left            =   120
            TabIndex        =   41
            Top             =   1660
            Width           =   2415
            _ExtentX        =   4260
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
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้จัดการ/เจ้าของกิจการ"
            Height          =   195
            Left            =   60
            TabIndex        =   118
            Top             =   1440
            Width           =   1605
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "โทรศัพท์"
            Height          =   240
            Left            =   60
            TabIndex        =   94
            Top             =   2100
            Width           =   675
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            Height          =   195
            Left            =   60
            TabIndex        =   93
            Top             =   600
            Width           =   300
         End
      End
      Begin VB.OptionButton optRepair_N 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ยกเลิกการซ่อม"
         Height          =   375
         Left            =   1890
         TabIndex        =   47
         Top             =   3480
         Width           =   915
      End
      Begin VB.OptionButton optRepair_Y 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ซ่อม"
         Height          =   315
         Left            =   1200
         TabIndex        =   46
         Top             =   3510
         Value           =   -1  'True
         Width           =   615
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00E8EFE0&
         Height          =   5055
         Left            =   2880
         TabIndex        =   85
         Top             =   60
         Width           =   8655
         Begin VB.Frame fraParts 
            BackColor       =   &H00E8EFE0&
            Height          =   1660
            Left            =   60
            TabIndex        =   97
            Top             =   3345
            Width           =   6315
            Begin VB.CommandButton cmdEqSystem 
               Caption         =   "..."
               Height          =   300
               Index           =   0
               Left            =   3360
               TabIndex        =   153
               Top             =   207
               Width           =   300
            End
            Begin EMS.SmartTextBox txtPartOrder 
               Height          =   315
               Left            =   1230
               TabIndex        =   125
               Top             =   200
               Width           =   555
               _ExtentX        =   979
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtPart_Service_Private_Desc 
               Height          =   315
               Left            =   1230
               TabIndex        =   69
               Top             =   540
               Width           =   4875
               _ExtentX        =   8599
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
            Begin EMS.SmartTextBox txtPart_No 
               Height          =   315
               Left            =   1230
               TabIndex        =   70
               Top             =   890
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   50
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
            Begin EMS.SmartTextBox txtPart_Total 
               Height          =   315
               Left            =   1230
               TabIndex        =   72
               Top             =   1230
               Width           =   1965
               _ExtentX        =   3466
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   9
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
            Begin EMS.SmartTextBox txtPart_Code 
               Height          =   315
               Left            =   4530
               TabIndex        =   71
               Top             =   890
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   10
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
            Begin EMS.SmartTextBox txtPartPrice 
               Height          =   315
               Left            =   4530
               TabIndex        =   73
               Top             =   1230
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   9999999999999.99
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
            Begin EMS.SmartTextBox txtEqSystemCode 
               Height          =   315
               Index           =   0
               Left            =   2640
               TabIndex        =   154
               Top             =   200
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   999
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
            Begin EMS.SmartTextBox txtEqSystemName 
               Height          =   315
               Index           =   0
               Left            =   3690
               TabIndex        =   155
               TabStop         =   0   'False
               Top             =   200
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin VB.Label lblEqSystem 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสระบบ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   0
               Left            =   1935
               TabIndex        =   156
               Top             =   260
               Width           =   660
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ลำดับที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   705
               TabIndex        =   126
               Top             =   260
               Width           =   480
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วย"
               Height          =   195
               Left            =   3225
               TabIndex        =   123
               Top             =   1290
               Width           =   420
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ราคารวม"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3855
               TabIndex        =   102
               Top             =   1290
               Width           =   630
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสพัสดุ"
               Height          =   195
               Left            =   3885
               TabIndex        =   101
               Top             =   950
               Width           =   600
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   690
               TabIndex        =   100
               Top             =   1290
               Width           =   495
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขอะไหล่"
               Height          =   195
               Left            =   90
               TabIndex        =   99
               Top             =   950
               Width           =   1095
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่ออะไหล่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   540
               TabIndex        =   98
               Top             =   600
               Width           =   645
            End
         End
         Begin VB.Frame fraJobs 
            BackColor       =   &H00E8EFE0&
            Height          =   1660
            Left            =   60
            TabIndex        =   104
            Top             =   3350
            Visible         =   0   'False
            Width           =   6315
            Begin VB.CommandButton cmdEqSystem 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   3330
               TabIndex        =   149
               Top             =   200
               Width           =   315
            End
            Begin EMS.SmartTextBox txtJobOrder 
               Height          =   315
               Left            =   1230
               TabIndex        =   128
               Top             =   200
               Width           =   555
               _ExtentX        =   979
               _ExtentY        =   556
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
            Begin VB.CommandButton cmdJobFinish_Date 
               Height          =   315
               Left            =   2430
               Style           =   1  'Graphical
               TabIndex        =   61
               Top             =   1230
               Width           =   315
            End
            Begin EMS.SmartTextBox txtJob_Service_Private_Desc 
               Height          =   315
               Left            =   1230
               TabIndex        =   58
               Top             =   540
               Width           =   4965
               _ExtentX        =   8758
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
            Begin EMS.SmartTextBox txtJobPrice 
               Height          =   315
               Left            =   1230
               TabIndex        =   59
               Top             =   890
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   99999999999.99
               MaxLength       =   17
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
            Begin MSMask.MaskEdBox mskJobFinish_Date 
               Height          =   315
               Left            =   1230
               TabIndex        =   60
               Top             =   1230
               Width           =   1155
               _ExtentX        =   2037
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtEqSystemCode 
               Height          =   315
               Index           =   1
               Left            =   2610
               TabIndex        =   150
               Top             =   200
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   999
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
            Begin EMS.SmartTextBox txtEqSystemName 
               Height          =   315
               Index           =   1
               Left            =   3660
               TabIndex        =   151
               TabStop         =   0   'False
               Top             =   200
               Width           =   2535
               _ExtentX        =   4471
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin VB.Label lblEqSystem 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสระบบ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   1
               Left            =   1905
               TabIndex        =   152
               Top             =   260
               Width           =   660
            End
            Begin VB.Label Label27 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ลำดับที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   690
               TabIndex        =   127
               Top             =   260
               Width           =   480
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่แล้วเสร็จ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   225
               TabIndex        =   107
               Top             =   1290
               Width           =   960
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ราคา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   840
               TabIndex        =   106
               Top             =   950
               Width           =   345
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รายละเอียด"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   375
               TabIndex        =   105
               Top             =   600
               Width           =   810
            End
         End
         Begin VB.CommandButton cmdCopyF128 
            Caption         =   "คัดลอกรายการตรวจรับ"
            Height          =   300
            Left            =   60
            TabIndex        =   160
            Top             =   3015
            Width           =   1800
         End
         Begin VB.CommandButton cmdAddDesc 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   7320
            TabIndex        =   62
            Top             =   3840
            Width           =   1185
         End
         Begin VB.CommandButton cmdEditDesc 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   7320
            TabIndex        =   63
            Top             =   4230
            Width           =   1185
         End
         Begin VB.CommandButton cmdDelDesc 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   7320
            TabIndex        =   64
            Top             =   4560
            Width           =   1185
         End
         Begin VB.OptionButton optJobs 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายการซ่อม"
            Height          =   300
            Left            =   2880
            TabIndex        =   57
            Top             =   3030
            Width           =   1200
         End
         Begin VB.OptionButton optParts 
            BackColor       =   &H00E8EFE0&
            Caption         =   "อะไหล่"
            Height          =   300
            Left            =   1995
            TabIndex        =   56
            Top             =   3030
            Value           =   -1  'True
            Width           =   800
         End
         Begin GridEX20.GridEX grdData3 
            Height          =   2835
            Left            =   60
            TabIndex        =   53
            Top             =   120
            Width           =   8535
            _ExtentX        =   15055
            _ExtentY        =   5001
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   7
            Column(1)       =   "frmEMSS423.frx":0000
            Column(2)       =   "frmEMSS423.frx":0148
            Column(3)       =   "frmEMSS423.frx":024C
            Column(4)       =   "frmEMSS423.frx":0354
            Column(5)       =   "frmEMSS423.frx":044C
            Column(6)       =   "frmEMSS423.frx":054C
            Column(7)       =   "frmEMSS423.frx":0644
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS423.frx":0750
            FormatStyle(2)  =   "frmEMSS423.frx":0830
            FormatStyle(3)  =   "frmEMSS423.frx":098C
            FormatStyle(4)  =   "frmEMSS423.frx":0A3C
            FormatStyle(5)  =   "frmEMSS423.frx":0AF0
            FormatStyle(6)  =   "frmEMSS423.frx":0BC8
            ImageCount      =   0
            PrinterProperties=   "frmEMSS423.frx":0C80
         End
         Begin EMS.SmartTextBox txtElse 
            Height          =   315
            Left            =   7170
            TabIndex        =   55
            Top             =   3360
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   22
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
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   7170
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   3000
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtTotF128 
            Height          =   315
            Left            =   5280
            TabIndex        =   161
            TabStop         =   0   'False
            Top             =   3000
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รวมตรวจรับ"
            Height          =   195
            Left            =   4350
            TabIndex        =   162
            Top             =   3060
            Width           =   855
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รวม"
            Height          =   195
            Left            =   6780
            TabIndex        =   121
            Top             =   3060
            Width           =   285
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าอื่นๆ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6585
            TabIndex        =   103
            Top             =   3420
            Width           =   480
         End
      End
      Begin VB.Frame fraCancelJob 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อุปสรรค (หัวหน้าซ่อม)"
         ForeColor       =   &H00FF0000&
         Height          =   1305
         Left            =   120
         TabIndex        =   119
         Top             =   3810
         Visible         =   0   'False
         Width           =   2655
         Begin VB.CommandButton cmdClose_Date_N 
            Height          =   300
            Left            =   2220
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   960
            Width           =   300
         End
         Begin MSMask.MaskEdBox mskClose_Date_N 
            Height          =   300
            Left            =   1020
            TabIndex        =   49
            Top             =   960
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtObstacle 
            Height          =   315
            Left            =   120
            TabIndex        =   48
            Top             =   240
            Width           =   2415
            _ExtentX        =   4260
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
         Begin EMS.ComboSelect cboCloseName_N 
            Height          =   315
            Left            =   120
            TabIndex        =   148
            Top             =   600
            Width           =   2430
            _ExtentX        =   4286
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
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   660
            TabIndex        =   120
            Top             =   1013
            Width           =   315
         End
      End
      Begin VB.Frame fraCloseJob 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ลงชื่อปิดงาน (หัวหน้าซ่อม)"
         ForeColor       =   &H00FF0000&
         Height          =   1305
         Left            =   120
         TabIndex        =   86
         Top             =   3810
         Width           =   2655
         Begin VB.CommandButton cmdClose_Date_Y 
            Height          =   300
            Left            =   2220
            Style           =   1  'Graphical
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   780
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskClose_Date_Y 
            Height          =   300
            Left            =   1050
            TabIndex        =   51
            Top             =   780
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboCloseName_Y 
            Height          =   315
            Left            =   120
            TabIndex        =   147
            Top             =   360
            Width           =   2430
            _ExtentX        =   4286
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
         Begin VB.Label lblDate23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   660
            TabIndex        =   87
            Top             =   780
            Width           =   315
         End
      End
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   5535
      Left            =   0
      TabIndex        =   79
      Top             =   1020
      Width           =   11655
      Begin VB.CheckBox chkApprove 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อนุมัติ"
         Height          =   255
         Left            =   10530
         TabIndex        =   142
         Top             =   3090
         Width           =   735
      End
      Begin VB.Frame fraApprover 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้อนุมัติ"
         Height          =   1455
         Left            =   8490
         TabIndex        =   136
         Top             =   3300
         Width           =   3015
         Begin VB.CommandButton cmdApproverDate 
            Height          =   300
            Left            =   1965
            Style           =   1  'Graphical
            TabIndex        =   137
            Top             =   1045
            Width           =   375
         End
         Begin EMS.SmartTextBox txtApprovePosition 
            Height          =   315
            Left            =   840
            TabIndex        =   138
            Top             =   675
            Width           =   2025
            _ExtentX        =   3572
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
         Begin MSMask.MaskEdBox mskApproverDate 
            Height          =   315
            Left            =   840
            TabIndex        =   139
            Top             =   1035
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboApproveName 
            Height          =   315
            Left            =   120
            TabIndex        =   145
            Top             =   300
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
            Left            =   450
            TabIndex        =   129
            Top             =   1095
            Width           =   315
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   165
            TabIndex        =   141
            Top             =   735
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
            TabIndex        =   140
            Top             =   1410
            Width           =   795
         End
      End
      Begin VB.Frame fraReporter 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้ทำรายงาน"
         ForeColor       =   &H00FF0000&
         Height          =   1455
         Left            =   5130
         TabIndex        =   130
         Top             =   3300
         Width           =   3015
         Begin VB.CommandButton cmdReporterDate 
            Height          =   300
            Left            =   1935
            Style           =   1  'Graphical
            TabIndex        =   131
            Top             =   1045
            Width           =   375
         End
         Begin EMS.SmartTextBox txtReportPosition 
            Height          =   315
            Left            =   840
            TabIndex        =   132
            Top             =   675
            Width           =   1995
            _ExtentX        =   3519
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
         Begin MSMask.MaskEdBox mskReporterDate 
            Height          =   315
            Left            =   840
            TabIndex        =   133
            Top             =   1035
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboReportName 
            Height          =   315
            Left            =   120
            TabIndex        =   144
            Top             =   300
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
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   195
            TabIndex        =   135
            Top             =   735
            Width           =   600
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   134
            Top             =   1095
            Width           =   315
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ระบุพัสดุที่ส่งไปด้วย"
         Height          =   2925
         Left            =   5040
         TabIndex        =   108
         Top             =   120
         Width           =   6495
         Begin VB.CommandButton cmdDel_Part 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   3240
            TabIndex        =   27
            Top             =   2460
            Width           =   1275
         End
         Begin VB.CommandButton cmdSelectPart 
            Caption         =   "เลือกใบเบิก"
            Height          =   300
            Left            =   1800
            TabIndex        =   26
            Top             =   2460
            Width           =   1275
         End
         Begin GridEX20.GridEX grdData2 
            Height          =   2085
            Left            =   60
            TabIndex        =   25
            Top             =   240
            Width           =   6315
            _ExtentX        =   11139
            _ExtentY        =   3678
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   6
            Column(1)       =   "frmEMSS423.frx":0E58
            Column(2)       =   "frmEMSS423.frx":0F84
            Column(3)       =   "frmEMSS423.frx":1088
            Column(4)       =   "frmEMSS423.frx":1190
            Column(5)       =   "frmEMSS423.frx":145C
            Column(6)       =   "frmEMSS423.frx":155C
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS423.frx":1654
            FormatStyle(2)  =   "frmEMSS423.frx":1734
            FormatStyle(3)  =   "frmEMSS423.frx":1890
            FormatStyle(4)  =   "frmEMSS423.frx":1940
            FormatStyle(5)  =   "frmEMSS423.frx":19F4
            FormatStyle(6)  =   "frmEMSS423.frx":1ACC
            ImageCount      =   0
            PrinterProperties=   "frmEMSS423.frx":1B84
         End
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10440
         TabIndex        =   38
         Top             =   5160
         Width           =   1100
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9270
         TabIndex        =   37
         Top             =   5160
         Width           =   1100
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Height          =   4635
         Left            =   120
         TabIndex        =   80
         Top             =   120
         Width           =   4875
         Begin VB.CommandButton cmdExport 
            Caption         =   "นำลงไฟล์"
            Height          =   300
            Left            =   3630
            TabIndex        =   158
            Top             =   3900
            Width           =   1185
         End
         Begin VB.CommandButton cmdCopy 
            Caption         =   "คัดลอกรายการ"
            Height          =   300
            Left            =   1900
            TabIndex        =   157
            Top             =   3900
            Width           =   1220
         End
         Begin VB.ComboBox cboService_code 
            Height          =   315
            ItemData        =   "frmEMSS423.frx":1D5C
            Left            =   1080
            List            =   "frmEMSS423.frx":1D5E
            TabIndex        =   21
            Top             =   3900
            Width           =   735
         End
         Begin VB.CommandButton cmdDel_Eq 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   3630
            TabIndex        =   24
            Top             =   4260
            Width           =   1185
         End
         Begin VB.CommandButton cmdAdd_Eq 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   1170
            TabIndex        =   22
            Top             =   4260
            Width           =   1185
         End
         Begin VB.CommandButton cmdSysCode 
            Caption         =   "..."
            Height          =   300
            Left            =   2100
            TabIndex        =   19
            Top             =   3540
            Width           =   300
         End
         Begin EMS.SmartTextBox txtEq_system_id 
            Height          =   315
            Left            =   1080
            TabIndex        =   18
            Top             =   3540
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999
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
         Begin EMS.SmartTextBox txtEq_system_name 
            Height          =   315
            Left            =   2460
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   3540
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin GridEX20.GridEX grdData1 
            Height          =   2835
            Left            =   120
            TabIndex        =   16
            Top             =   240
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   5001
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   4
            Column(1)       =   "frmEMSS423.frx":1D60
            Column(2)       =   "frmEMSS423.frx":1E84
            Column(3)       =   "frmEMSS423.frx":1F88
            Column(4)       =   "frmEMSS423.frx":2088
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS423.frx":2360
            FormatStyle(2)  =   "frmEMSS423.frx":2440
            FormatStyle(3)  =   "frmEMSS423.frx":259C
            FormatStyle(4)  =   "frmEMSS423.frx":264C
            FormatStyle(5)  =   "frmEMSS423.frx":2700
            FormatStyle(6)  =   "frmEMSS423.frx":27D8
            ImageCount      =   0
            PrinterProperties=   "frmEMSS423.frx":2890
         End
         Begin EMS.SmartTextBox txtRepair_Desc 
            Height          =   315
            Left            =   1080
            TabIndex        =   17
            Top             =   3180
            Width           =   3660
            _ExtentX        =   6456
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
         Begin MSComDlg.CommonDialog cmdDialog 
            Left            =   120
            Top             =   4080
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
            Filter          =   "*.txt"
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1080
            TabIndex        =   159
            Top             =   3180
            Visible         =   0   'False
            Width           =   3660
            _ExtentX        =   6456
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
         Begin VB.CommandButton cmdEdit_Eq 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   2400
            TabIndex        =   23
            Top             =   4260
            Width           =   1185
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   120
            TabIndex        =   84
            Top             =   3180
            Width           =   915
         End
         Begin VB.Label Label44 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสบริการ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   180
            TabIndex        =   82
            Top             =   3900
            Width           =   855
         End
         Begin VB.Label lblSysCode 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสระบบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   300
            TabIndex        =   81
            Top             =   3540
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   300
         Left            =   4800
         TabIndex        =   36
         Top             =   5160
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   3660
         TabIndex        =   35
         Top             =   5160
         Width           =   1100
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   300
         Left            =   2520
         TabIndex        =   34
         Top             =   5160
         Width           =   1100
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   1380
         TabIndex        =   33
         Top             =   5160
         Width           =   1100
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   300
         Left            =   240
         TabIndex        =   32
         Top             =   5160
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtCreate_User 
         Height          =   315
         Left            =   720
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   4800
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
         Left            =   3300
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   4800
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   4800
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
         Left            =   9360
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   4800
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   240
         TabIndex        =   91
         Top             =   4800
         Width           =   435
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2670
         TabIndex        =   90
         Top             =   4800
         Width           =   645
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8430
         TabIndex        =   89
         Top             =   4860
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
         Top             =   4860
         Width           =   675
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   30
      TabIndex        =   122
      Top             =   630
      Width           =   3705
      Begin EMS_Control.SmartTab SmartTab2 
         Height          =   375
         Left            =   0
         TabIndex        =   15
         Top             =   10
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   661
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
   End
   Begin VB.CommandButton cmdEA2 
      Caption         =   "..."
      Height          =   315
      Left            =   11340
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   30
      Width           =   315
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   68
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtEA2 
      Height          =   315
      Left            =   9840
      TabIndex        =   7
      Top             =   30
      Width           =   1485
      _ExtentX        =   2619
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
   Begin EMS.SmartTextBox txtPeriod 
      Height          =   315
      Left            =   7840
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   690
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin EMS.SmartTextBox txtMakeName 
      Height          =   315
      Left            =   1500
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin EMS.SmartTextBox txtModelName 
      Height          =   315
      Left            =   2640
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin MSMask.MaskEdBox mskStartDate 
      Height          =   315
      Left            =   9840
      TabIndex        =   13
      Top             =   367
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin EMS.SmartTextBox txtP126_NO_IN 
      Height          =   315
      Left            =   7840
      TabIndex        =   6
      Top             =   30
      Width           =   1095
      _ExtentX        =   1931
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
   Begin EMS.SmartTextBox txtP126_NO_OUT 
      Height          =   315
      Left            =   7840
      TabIndex        =   11
      Top             =   360
      Width           =   1095
      _ExtentX        =   1931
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
   Begin VB.OptionButton optLubricate 
      BackColor       =   &H00FFFFFF&
      Caption         =   "บริการหล่อลื่น"
      Height          =   255
      Left            =   4050
      TabIndex        =   0
      Top             =   0
      Width           =   1395
   End
   Begin VB.OptionButton optRepair 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ซ่อมบำรุง"
      Height          =   255
      Left            =   5430
      TabIndex        =   1
      Top             =   0
      Value           =   -1  'True
      Width           =   1275
   End
   Begin VB.Frame fraP608 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   345
      Left            =   3780
      TabIndex        =   115
      Top             =   270
      Visible         =   0   'False
      Width           =   3120
      Begin VB.CommandButton cmdP608 
         Caption         =   "..."
         Height          =   315
         Left            =   2800
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   0
         Width           =   315
      End
      Begin EMS.SmartTextBox txtP608 
         Height          =   315
         Left            =   930
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   0
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label lblP608 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่พ.6-08"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   45
         TabIndex        =   116
         Top             =   60
         Width           =   840
      End
   End
   Begin VB.Frame fraP601 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   675
      Left            =   3780
      TabIndex        =   112
      Top             =   270
      Width           =   3140
      Begin VB.CommandButton cmdP405 
         Caption         =   "..."
         Height          =   315
         Left            =   2800
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin EMS.SmartTextBox txtP601 
         Height          =   315
         Left            =   930
         TabIndex        =   113
         Top             =   0
         Width           =   1935
         _ExtentX        =   3413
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
      Begin EMS.SmartTextBox txtP405 
         Height          =   315
         Left            =   930
         TabIndex        =   9
         Top             =   360
         Width           =   1860
         _ExtentX        =   3281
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
      Begin VB.Label lblP405 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่พ.4-05"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   15
         TabIndex        =   117
         Top             =   420
         Width           =   840
      End
      Begin VB.Label lblP601 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่พ.6-01"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   -90
         TabIndex        =   114
         Top             =   0
         Width           =   975
      End
   End
   Begin EMS.SmartTextBox txtMachineNo 
      Height          =   315
      Left            =   90
      TabIndex        =   143
      TabStop         =   0   'False
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin VB.CommandButton cmdStartDate 
      Height          =   315
      Left            =   11080
      Style           =   1  'Graphical
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   360
      Width           =   375
   End
   Begin VB.Label lblStatus 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "สถานะ -"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   8400
      TabIndex        =   124
      Top             =   720
      Width           =   555
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "หมายเลขเครื่องจักรกล"
      Height          =   195
      Left            =   30
      TabIndex        =   111
      Top             =   0
      Width           =   1560
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "พ.1-26 ออก"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7010
      TabIndex        =   110
      Top             =   420
      Width           =   795
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "พ.1-26 เข้า"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7055
      TabIndex        =   109
      Top             =   90
      Width           =   750
   End
   Begin VB.Label lblDate0 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เริ่มงาน"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   9225
      TabIndex        =   83
      Top             =   420
      Width           =   540
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ยี่ห้อ"
      Height          =   195
      Left            =   1920
      TabIndex        =   78
      Top             =   0
      Width           =   300
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "รุ่น"
      Height          =   195
      Left            =   3090
      TabIndex        =   77
      Top             =   0
      Width           =   210
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "งวด"
      Height          =   255
      Left            =   7430
      TabIndex        =   75
      Top             =   690
      Width           =   375
   End
   Begin VB.Label lblEA2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เลขที่ EA2"
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   9060
      TabIndex        =   74
      Top             =   90
      Width           =   705
   End
End
Attribute VB_Name = "frmEMSS423"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS423"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "บันทึกงานซ่อม หรือ บริการส่วนเอกชน"

Private Const CONST_EQ_SYSTEM_LEVEL_MAIN = "1"

Private Const CONST_DOC_STATUS_OPEN_NAME = "รอจัดจ้าง"
Private Const CONST_DOC_STATUS_CLOSE_NAME = "ปิด"
Private Const CONST_DOC_STATUS_PROCUMENT_NAME = "จัดจ้าง"

Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"
Private Const CONST_SERVICE_OPTION_INSERT = "I"

Private Const CONST_PRIVATE_FLAG_JOB_LUBRICATE = "L"
Private Const CONST_PRIVATE_FLAG_JOB_REPAIR = "R"

Private Const CONST_PRIVATE_FLAG_PART = "P"
Private Const CONST_PRIVATE_FLAG_REPAIR = "R"

Private Const CONST_PRIVATE_FLAG_PART_NAME = "อะไหล่"
Private Const CONST_PRIVATE_FLAG_REPAIR_NAME = "รายการซ่อม"

Private Const CONST_REPAIR_COL_COUNT = 6
Private Const CONST_REPAIR_NUMBER = 0
Private Const CONST_REPAIR_DESC = 1
Private Const CONST_REPAIR_EQ_SYSTEM_CODE = 2
Private Const CONST_REPAIR_SERVICE_CODE = 3
Private Const CONST_REPAIR_EQ_SYSTEM_ID = 4
Private Const CONST_REPAIR_EQ_SYSTEM_NAME = 5

Private Const CONST_PART_COL_COUNT = 13
Private Const CONST_PART_REQ_DOC_NO = 0
Private Const CONST_PART_MAKE_CODE = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_PART_TYPE_CODE = 4
Private Const CONST_PART_SEND_QUANTITY = 5
Private Const CONST_PART_UNIT_PRICE = 6
Private Const CONST_PART_REQ_ID = 7
Private Const CONST_PART_ID = 8
Private Const CONST_PART_MAKE_NAME = 9
Private Const CONST_PART_TYPE_ID = 10
Private Const CONST_PART_TYPE_NAME = 11
Private Const CONST_PART_PAY_ID = 12

Private Const CONST_DESC_COL_COUNT = 12
Private Const CONST_DESC_PART_ORDER = 0
Private Const CONST_DESC_FLAG_PART = 1
Private Const CONST_DESC_EQ_SYSTEM_CODE = 2
Private Const CONST_DESC_SERVICE_PRIVATE_DESC = 3
Private Const CONST_DESC_PART_NO = 4
Private Const CONST_DESC_PART_QUANTITY = 5
Private Const CONST_DESC_PART_CODE = 6
Private Const CONST_DESC_PRICE = 7
Private Const CONST_DESC_FINISH_DATE = 8
Private Const CONST_DESC_EQ_SYSTEM_ID = 9
Private Const CONST_DESC_EQ_SYSTEM_NAME = 10
Private Const CONST_DESC_FLAG_PART_CODE = 11

'*********** MODE *************
Private MainMode As Enum_ScrMode
Private EquipMode As Enum_ScrMode
Private DescMode As Enum_ScrMode
Private ScreenMode As String

'*********** ARRAY ************
Private mCArray1 As CGrdArray
Private mCArray2 As CGrdArray
Private mCArray3 As CGrdArray
Private mCArrayExp As CGrdArray

Private mCGridEx1 As CGridEX
Private mCGridEx2 As CGridEX
Private mCGridEx3 As CGridEX

Private mSERVICE_PRIVATE_ID As String
Private mDOC_NO As String
Private mEq_system_id As String
Private mSERVICE_TABLE_ID As String
Private mREPAIR_REQ_ID As String
Private mREPAIR_ORDER_ID As String
Private mDOH_ID As String
Private mSP_ID As String
Private mSP_DESC As String
Private mEQ_MAKE_CODE As String
Private mEQ_MODEL_CODE As String
Private mOrg_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mDoc_status_Procument As Boolean
Private mDocSTATUS As String
Private mPartReqStatus As String

Private mGetServicePrivateOption As String
Private mPartReqDesc As String
Private mP405StartDate As String
Private mWarning As Boolean
Private bFromMenu As Boolean

Public Property Let SetServicePrivateID(pData As String)
   mSERVICE_PRIVATE_ID = pData
End Property

Public Property Let SetIsWarning(pData As Boolean)
   mWarning = pData
End Property

Public Property Let SetFromMenu(pData As Boolean)
   bFromMenu = pData
End Property

Public Property Let SetScreenMode(pMode As String)
   If pMode = "L" Then            'Lubricate หล่อลื่น
      ScreenMode = CONST_PRIVATE_FLAG_JOB_LUBRICATE
   ElseIf pMode = "R" Then  'Repair   ซ่อมบำรุง
      ScreenMode = CONST_PRIVATE_FLAG_JOB_REPAIR
   End If
End Property


Private Sub chkApprove_Click()
On Error GoTo ErrHandle

   Select Case chkApprove.value
      Case 0
         fraApprover.ForeColor = CONST_TEXT_BLACK
         Label29.ForeColor = CONST_TEXT_BLACK
         lblApproverDate.ForeColor = CONST_TEXT_BLACK
         lblApproverDate.Visible = False
         mskApproverDate.Visible = False
         cmdApproverDate.Visible = False
      Case 1
         fraApprover.ForeColor = CONST_TEXT_BLUE
         Label29.ForeColor = CONST_TEXT_BLUE
         lblApproverDate.ForeColor = CONST_TEXT_BLUE
         lblApproverDate.Visible = True
         mskApproverDate.Visible = True
         cmdApproverDate.Visible = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkClose_Job_Click()
On Error GoTo ErrHandle
   
   fraCloseJob.Visible = True
   fraCancelJob.Visible = False
      
   If chkClose_Job.value = 1 Then
      optRepair_N.Visible = True
      optRepair_Y.Visible = True
      optRepair_Y.value = True
      optRepair_N.value = False
   
      lblDate23.Visible = True
      mskClose_Date_Y.Visible = True
      cmdClose_Date_Y.Visible = True
      Label22.Visible = True
      mskClose_Date_N.Visible = True
      cmdClose_Date_N.Visible = True
   Else
      optRepair_N.Visible = False
      optRepair_Y.Visible = False
      
      lblDate23.Visible = False
      mskClose_Date_Y.Visible = False
      cmdClose_Date_Y.Visible = False
      Label22.Visible = False
      mskClose_Date_N.Visible = False
      cmdClose_Date_N.Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkClose_Job_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Eq_Click()
On Error GoTo ErrHandle

   EquipMode = Add
   cmdSysCode.Enabled = True
   Call ClearDataRepair_Detail
   Call Case_AddDataRepair
   Call SetTextRepair(True)
   grdData1.Enabled = False
   mLock.UnlockUI
   If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearDataRepair_Detail()
On Error GoTo ErrHandle

   txtRepair_Desc.Text = ""
   txtEq_system_id.Text = ""
   txtEq_system_name.Text = ""
   cboService_code.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataRepair_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearDataRepair_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataRepair()
On Error GoTo ErrHandle

   cmdCopy.Enabled = False
   cmdAdd_Eq.Enabled = False
   cmdEdit_Eq.Enabled = True
   cmdDel_Eq.Enabled = True
   'cmdEdit_Eq.Caption = "ตกลง"
   'cmdDel_Eq.Caption = "ยกเลิก"
   cmdEdit_Eq.Caption = "บันทึกรายการ"
   cmdDel_Eq.Caption = "ยกเลิกรายการ"
'   cmdSave.Enabled = False
'   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataRepair")
   err.Raise gErrhandler.LastErrNo, "Case_AddDataRepair", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDesc_Click()
On Error GoTo ErrHandle

   DescMode = Add
   cmdJobFinish_Date.Enabled = True
   cmdCopyF128.Enabled = False
   Call ClearDataDesc_Detail
   Call Case_AddDataDesc
   Call SetTextDesc(True)
   txtPartOrder.Text = CStr(mCArray3.ItemCount + 1)
   txtJobOrder.Text = CStr(mCArray3.ItemCount + 1)
   grdData3.Enabled = False
   mLock.UnlockUI
   optParts.Enabled = True
   optJobs.Enabled = True
   If optParts.Enabled Then
      optParts.value = True
      optParts.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDesc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Case_AddDataDesc()
On Error GoTo ErrHandle

   cmdAddDesc.Enabled = False
   cmdEditDesc.Enabled = True
   cmdDelDesc.Enabled = True
   'cmdEditDesc.Caption = "ตกลง"
   'cmdDelDesc.Caption = "ยกเลิก"
   cmdEditDesc.Caption = "บันทึกรายการ"
   cmdDelDesc.Caption = "ยกเลิกรายการ"
'   cmdSave2.Enabled = False
'   cmdCancel2.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataDesc")
   err.Raise gErrhandler.LastErrNo, "Case_AddDataDesc", gErrhandler.LastErrMsg
End Sub

Private Sub cmdApproverDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskApproverDate)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApproverDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearForm
   If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
      MainMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      Call SetRepairMode
      Call SetDescMode
      Call AddService_code
      Call FillDataGrdData1
      Call FillDataGrdData3
      Call SetEdit2(True)
      Call SumPrice
      If mDoc_status_Procument = True Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      Else
         cmdEdit.Enabled = True
         cmdDelete.Enabled = True
      End If
   End If
   
   If DescMode = Add Then
      cmdEditDesc.Caption = "แก้ไขรายการ"
      cmdDelDesc.Caption = "ลบรายการ"
   End If
   
   
   Call SetTextDesc(False, True)
   DescMode = Initial
   optParts.Enabled = False
   optJobs.Enabled = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   txtEA2.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_date_N_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskClose_Date_N)
   With mskClose_Date_N
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Date_N_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_date_Y_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskClose_Date_Y)
   With mskClose_Date_Y
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Date_Y_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCopy_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sServicePrivateId As String
   Dim frm As frmEMSS423s
   Set frm = New frmEMSS423s
   
   frm.show vbModal
   If frm.Event_Select Then
   
   If frm.Event_Select Then
      sServicePrivateId = frm.SERVICE_PRIVATE_ID

      If Not CopyDetail(sServicePrivateId) Then GoTo BEFORE_EXIT
         Call SetRepairMode
         Call FillDataGrdData1
      End If
   End If
   
   Unload frm
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopy_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CopyDetail(servicePrivateId As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim change_engine As String
Dim temp As String
Dim selFormatMask As String
Dim Rep_code As String
Dim Rep_name As String
Dim strForJob As String
Dim i As Long

CopyDetail = False

   mCArray1.Clear
   mCGridEx1.DataClear
   mCGridEx1.Rebind
     
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_ID", servicePrivateId) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E4_GetServicePrivateDtl", pSASD, rcode) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then
         GoTo BEFORE_EXIT
   End If
   
   '***************GrdData1****************
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = Val(sData)

   ReDim pData(CONST_REPAIR_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_REPAIR_NUMBER) = i + 1
      pData(CONST_REPAIR_DESC) = gSASc.SASDGetValue(rcode, "REPAIR_DESC" & "[" & i & "]")
      pData(CONST_REPAIR_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_CODE" & "[" & i & "]")
      pData(CONST_REPAIR_SERVICE_CODE) = gSASc.SASDGetValue(rcode, "SERVICE_CODE" & "[" & i & "]")
      pData(CONST_REPAIR_EQ_SYSTEM_ID) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_ID" & "[" & i & "]")
      pData(CONST_REPAIR_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_NAME" & "[" & i & "]")
      mCArray1.Add pData
   Next i

   mCGridEx1.Rebind
   
   
   CopyDetail = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CopyDetail")
   err.Raise gErrhandler.LastErrNo, "CopyDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdCopyF128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, cmdCopyF128.Caption), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListServicePrivateRec Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearDataDesc_Detail
   Call FillDataGrdData3
   Call SumPrice
   Call SetTextDesc(True, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopyF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_Eq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim iRow As Long

   '************** Mode add **********
   If EquipMode = Add Then
      cmdEdit_Eq.Caption = "แก้ไขรายการ"
      cmdDel_Eq.Caption = "ลบรายการ"
      cmdSave.Enabled = True
      cmdCancel.Enabled = True
      Call ClearDataRepair_Detail
      Call FillDataGrdData1
      If grdData1.ItemCount > 0 Then
         cmdSysCode.Enabled = True
         Call SetTextRepair(True)
      Else
         cmdSysCode.Enabled = False
         Call SetTextRepair(False)
      End If
      EquipMode = Initial
      mLock.UnlockUI
      If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus
      GoTo BEFORE_EXIT:
   End If

   '************** Mode Delete **********
   If grdData1.row > 0 Then
      If mCArray1.ItemCount > 0 Then
         iRow = grdData1.row
         If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดของงานที่ทำ"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            mCArray1.Remove grdData1.RowIndex(grdData1.row)
            Call ListOrderSeq
            mCGridEx1.Rebind
            Call SetRepairMode
            If grdData1.ItemCount > 0 Then
               cmdSysCode.Enabled = True
               grdData1.row = iRow
            Else
               cmdSysCode.Enabled = False
            End If
            Call FillDataGrdData1
      End If
   End If

BEFORE_EXIT:
   grdData1.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDataGrdData1()
On Error GoTo ErrHandle

   If mCArray1.ItemCount > 0 Then
        mEq_system_id = Trim$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_ID))
        txtRepair_Desc.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_DESC)
        txtEq_system_id.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_CODE)
        txtEq_system_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_NAME)
        cboService_code.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_SERVICE_CODE)
        If MainMode = Add Or MainMode = Edit Then
            If Len(Trim$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_ID))) <> 0 Then
                cmdCopy.Enabled = True
                cmdAdd_Eq.Enabled = True
                cmdDel_Eq.Enabled = True
                cmdEdit_Eq.Enabled = True
            End If
        End If
   Else
        Call ClearDataRepair_Detail
        If MainMode <> Initial And MainMode <> Ready Then
            cmdCopy.Enabled = True
            cmdAdd_Eq.Enabled = True
            cmdDel_Eq.Enabled = False
            cmdEdit_Eq.Enabled = False
        End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData1")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub FillDataGrdData3()
On Error GoTo ErrHandle

   Dim tempFlag As String
   Dim temp As String

   If mCArray3.ItemCount > 0 Then
      tempFlag = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_FLAG_PART)
      Select Case tempFlag
      Case CONST_PRIVATE_FLAG_PART_NAME
         fraParts.Visible = True
         fraJobs.Visible = False
         optParts.value = True
         txtPartOrder.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_ORDER)
         txtPart_Service_Private_Desc.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_SERVICE_PRIVATE_DESC)
         txtPart_Code.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_CODE)
         txtPart_No.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_NO)
         txtPart_Total.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_QUANTITY)
         txtPartPrice.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PRICE)
         txtEqSystemCode(0).Text = mCArray3(grdData3.row, CONST_DESC_EQ_SYSTEM_CODE)
         txtEqSystemName(0).Text = mCArray3(grdData3.row, CONST_DESC_EQ_SYSTEM_NAME)
         txtEqSystemCode(0).tag = mCArray3(grdData3.row, CONST_DESC_EQ_SYSTEM_ID)
         
         txtJobOrder.Text = ""
         txtJob_Service_Private_Desc.Text = ""
         txtJobPrice.Text = ""
         mskJobFinish_Date.Text = gConstMskDate
         
      Case CONST_PRIVATE_FLAG_REPAIR_NAME
         fraParts.Visible = False
         fraJobs.Visible = True
         optJobs.value = True
         txtJobOrder.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_ORDER)
         txtJob_Service_Private_Desc.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_SERVICE_PRIVATE_DESC)
         txtJobPrice.Text = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PRICE)
         temp = mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_FINISH_DATE)
         If Len(temp) > 0 Then
            mskJobFinish_Date.Text = temp
         Else
            mskJobFinish_Date.Text = gConstMskDate
         End If
         txtEqSystemCode(1).Text = mCArray3(grdData3.row, CONST_DESC_EQ_SYSTEM_CODE)
         txtEqSystemName(1).Text = mCArray3(grdData3.row, CONST_DESC_EQ_SYSTEM_NAME)
         txtEqSystemCode(1).tag = mCArray3(grdData3.row, CONST_DESC_EQ_SYSTEM_ID)
         
         txtPartOrder.Text = ""
         txtPart_Service_Private_Desc.Text = ""
         txtPart_Code.Text = ""
         txtPart_No.Text = ""
         txtPart_Total.Text = ""
         txtPartPrice.Text = ""
      End Select
      If cmdEdit2.Enabled = False Then
          If Len(Trim$(mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_SERVICE_PRIVATE_DESC))) <> 0 Then
              cmdAddDesc.Enabled = True
              cmdDelDesc.Enabled = True
              cmdEditDesc.Enabled = True
          End If
      End If
   Else
      Call ClearDataDesc_Detail
      If cmdEdit2.Visible And cmdEdit2.Enabled = False Then
          cmdAddDesc.Enabled = True
          cmdDelDesc.Enabled = False
          cmdEditDesc.Enabled = False
      End If

   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData3")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData3", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDataDesc_Detail()
On Error GoTo ErrHandle

   '******* PART ********
   txtPartOrder.Text = ""
   txtPart_Code.Text = ""
   txtPart_No.Text = ""
   txtPart_Service_Private_Desc.Text = ""
   txtPart_Total.Text = ""
   txtPartPrice.Text = ""
   txtEqSystemCode(0).Text = ""
   txtEqSystemName(0).Text = ""
   
   '******* JOB *******
   txtJobOrder.Text = ""
   txtJob_Service_Private_Desc.Text = ""
   txtJobPrice.Text = ""
   mskJobFinish_Date.Text = gConstMskDate
   txtEqSystemCode(1).Text = ""
   txtEqSystemName(1).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataDesc_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearDataDesc_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCArray1.ItemCount
      mCArray1.data(i, CONST_REPAIR_NUMBER) = i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDel_Part_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim iRow As Long
   
   If grdData2.row > 0 Then
      If mCArray2.ItemCount > 0 Then
         iRow = grdData2.row
         If MsgBox(GetMsg(Delete_Data_Confirm, "รายการพัสดุ"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            mCArray2.Remove grdData2.RowIndex(grdData2.row)
            mCGridEx2.Rebind
            If grdData2.ItemCount > 0 Then
               grdData2.row = iRow
            End If
            Call SetPartMode
      End If
   End If

BEFORE_EXIT:
   grdData2.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_Part_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelDesc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim iRow As Long

   '************** Mode add **********
   If DescMode = Add Then
      cmdEditDesc.Caption = "แก้ไขรายการ"
      cmdDelDesc.Caption = "ลบรายการ"
      cmdSave2.Enabled = True
      cmdCancel2.Enabled = True
      cmdCopyF128.Enabled = True
      Call SetTextDesc(True, True)
      grdData3.Enabled = True
      Call ClearDataDesc_Detail
      Call FillDataGrdData3
      DescMode = Initial
      mLock.UnlockUI
      optParts.Enabled = False
      optJobs.Enabled = False
      GoTo BEFORE_EXIT:
   End If

   '************** Mode Delete **********
   If grdData3.row > 0 Then
      If mCArray3.ItemCount > 0 Then
         iRow = grdData3.row
         
         If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดการซ่อม / อะไหล่ที่ใช้"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         
         mCArray3.Remove grdData3.RowIndex(grdData3.row)
         mCGridEx3.Rebind
         If grdData3.ItemCount > 0 Then
            grdData3.row = iRow
         End If
         Call SetDesc(False)
         Call FillDataGrdData3
         Call SetTextDesc(True, True)
      End If
   End If

BEFORE_EXIT:
   Call SumPrice
   grdData3.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelDesc_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "บันทึกงานซ่อม หรือ บริการส่วนเอกชน"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteService Then GoTo BEFORE_EXIT
   MainMode = Initial
   Call SetMainMode(MainMode)
   cboService_code.Clear
   txtEA2.Text = ""
   mLock.UnlockUI
   If txtEA2.Enabled Then txtEA2.SetFocus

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

Private Function DeleteService() As Boolean
On Error GoTo ErrHandle
Dim mServiceName As String
Dim lngSin As Long
Dim lngSout As Long

   DeleteService = False
   
   mServiceName = "E4_DelServicePrivate"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "SERVICE_PRIVATE_ID", mSERVICE_PRIVATE_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskStartDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteService = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteService")
   err.Raise gErrhandler.LastErrNo, "DeleteService", gErrhandler.LastErrMsg
End Function

Private Sub cmdEA2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOC Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEA2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOC() As Boolean
On Error GoTo ErrHandle

   SelectDOC = False
   frmEMSS423s.show vbModal
   If frmEMSS423s.Event_Select Then
      Call ClearForm
      cboService_code.Clear
      mSERVICE_PRIVATE_ID = frmEMSS423s.SERVICE_PRIVATE_ID
      mDOC_NO = frmEMSS423s.SERVICE_PRIVATE_DOC_NO
      
      If Not GetMainData(CONST_SERVICE_OPTION_SEARCH) Then GoTo BEFORE_EXIT
      
      MainMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      Call SetRepairMode
      Call SetDescMode
      Call AddService_code
      Call FillDataGrdData1
      Call FillDataGrdData3
      Call SumPrice
      If mDoc_status_Procument = True Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      Else
         cmdEdit.Enabled = True
         cmdDelete.Enabled = True
      End If
   End If
   SelectDOC = True

BEFORE_EXIT:
   Unload frmEMSS423s
   Exit Function
ErrHandle:
   Unload frmEMSS423s
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   err.Raise gErrhandler.LastErrNo, "SelectDOC", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Eq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If EquipMode = Add Then
      If Not Validate_RepairDetail Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridRepair(True)
      cmdSysCode.Enabled = True
      grdData1.Enabled = False
      Call ClearDataRepair_Detail
      mLock.UnlockUI
      If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus
      GoTo BEFORE_EXIT
   End If

   '************** Mode Edit **********
   If Not Validate_RepairDetail Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridRepair(False)
   cmdSysCode.Enabled = False
   grdData1.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_RepairDetail() As Boolean
On Error GoTo ErrHandle
   Dim sFormat As String
   Dim intLenght As Integer
   Dim iFoundIndex As Integer

   Validate_RepairDetail = False
   
   If Not Validate_Repair_Eq Then
      GoTo BEFORE_EXIT
   End If
   
   If EquipMode = Add Then
      If mCArray1.FindItem(CONST_REPAIR_DESC, Trim$(txtRepair_Desc.Text)) <> 0 Then
         If mCArray1.FindItem(CONST_REPAIR_EQ_SYSTEM_CODE, Trim$(txtEq_system_id.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "รายละเอียด และ รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
   Else
      iFoundIndex = mCArray1.FindItem(CONST_REPAIR_DESC, Trim$(txtRepair_Desc.Text))
      If iFoundIndex <> 0 And iFoundIndex <> grdData1.row Then
         iFoundIndex = mCArray1.FindItem(CONST_REPAIR_EQ_SYSTEM_CODE, Trim$(txtEq_system_id.Text))
         If iFoundIndex <> 0 And iFoundIndex <> grdData1.row Then
            MsgBox GetMsg(Duplicate_Data, "รายละเอียด และ รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   Validate_RepairDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_RepairDetail")
   err.Raise gErrhandler.LastErrNo, "Validate_RepairDetail", gErrhandler.LastErrMsg
End Function

Private Function Validate_Repair_Eq() As Boolean
On Error GoTo ErrHandle

   Validate_Repair_Eq = False
   
   If Len(txtRepair_Desc.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtRepair_Desc.Enabled Then
         txtRepair_Desc.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Len(txtEq_system_id.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEq_system_id.Enabled Then
         txtEq_system_id.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtEq_system_name.Text) = 0 Then
      MsgBox GetMsg(Invalid_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEq_system_id.Enabled Then
         txtEq_system_id.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboService_code.Text)) > 0 Then
      If ListIndexID(cboService_code) = -1 Then
         MsgBox GetMsg(Invalid_Data, "รหัสบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboService_code.Enabled Then
            cboService_code.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   End If
   
   Validate_Repair_Eq = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Repair_Eq")
   err.Raise gErrhandler.LastErrNo, "Validate_Repair_Eq", gErrhandler.LastErrMsg
End Function

Private Sub Add_Data_To_GridRepair(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_REPAIR_COL_COUNT) As String

   pData(CONST_REPAIR_EQ_SYSTEM_ID) = mEq_system_id
   pData(CONST_REPAIR_DESC) = Trim$(txtRepair_Desc.Text)
   pData(CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(txtEq_system_id.Text)
   pData(CONST_REPAIR_EQ_SYSTEM_NAME) = Trim(txtEq_system_name.Text)
   pData(CONST_REPAIR_SERVICE_CODE) = Trim(cboService_code.Text)
   
   If blnAdd Then
      pData(CONST_REPAIR_NUMBER) = grdData1.ItemCount + 1
      mCArray1.Add pData
      mCGridEx1.Rebind
      grdData1.row = grdData1.ItemCount
   Else
      iRow = grdData1.row
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_DESC) = pData(CONST_REPAIR_DESC)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_ID) = pData(CONST_REPAIR_EQ_SYSTEM_ID)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_CODE) = pData(CONST_REPAIR_EQ_SYSTEM_CODE)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_NAME) = pData(CONST_REPAIR_EQ_SYSTEM_NAME)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_SERVICE_CODE) = pData(CONST_REPAIR_SERVICE_CODE)
      mCGridEx1.RefreshRowIndex (grdData1.row)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridRepair")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridRepair", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetEdit2(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetEdit2(bEnabled As Boolean)
On Error GoTo ErrHandle
   Dim UI As control
   
   If bEnabled = True Then
      fraTab.Enabled = True
      cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
      cmdExit.Enabled = True
      cmdExit.Visible = True
      cmdSave2.Visible = False
      cmdCancel2.Visible = False
      cmdRepair_Boss_Date.Enabled = False
      cmdClose_Date_Y.Enabled = False
      cmdClose_Date_N.Enabled = False
      cmdJobFinish_Date.Enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = True
            UI.TabStop = False
         ElseIf TypeOf UI Is MaskEdBox Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = False
            UI.TabStop = False
         End If
      Next
      txtEA2.Locked = False
      cmdEA2.Enabled = cBoolTag(cmdEA2.tag)
      Call SetDesc(bEnabled)
      Call SetTextDesc(False, True)
   Else
      fraTab.Enabled = False
      cmdEdit2.Enabled = False
      cmdExit.Enabled = False
      cmdExit.Visible = False
      cmdSave2.Enabled = True
      cmdSave2.Visible = True
      cmdCancel2.Enabled = True
      cmdCancel2.Visible = True
      cmdRepair_Boss_Date.Enabled = True
      cmdClose_Date_Y.Enabled = True
      cmdClose_Date_N.Enabled = True
      cmdJobFinish_Date.Enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is MaskEdBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = True
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = True
            UI.TabStop = True
         End If
      Next
      txtP405.Locked = True
      txtP126_NO_IN.Locked = True
      txtP126_NO_OUT.Locked = True
      txtEA2.Locked = True
      mskStartDate.Enabled = False
      cmdP405.Enabled = False
      cmdEA2.Enabled = False
      cmdStartDate.Enabled = False
      
      If SystemCode = CONST_SYSTEM_CODE_E3 Then
         optLubricate.Enabled = True
         optRepair.Enabled = False
      ElseIf SystemCode = CONST_SYSTEM_CODE_E4 Then
         optLubricate.Enabled = False
         optRepair.Enabled = True
      End If
      
      If CDbl(txtTotF128.Text) = 0 Then
         Call SetDesc(True)
         Call SetTextDesc(True, True)
      Else
         Call SetDesc(bEnabled)
         Call SetTextDesc(True, True)
      End If
      
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEdit2")
   err.Raise gErrhandler.LastErrNo, "SetEdit2", gErrhandler.LastErrMsg
End Sub

Private Sub SetDesc(bCanEdit As Boolean)
On Error GoTo ErrHandle

   If bCanEdit Then
      cmdCopyF128.Enabled = False
      cmdAddDesc.Enabled = False
      cmdEditDesc.Enabled = False
      cmdDelDesc.Enabled = False
   Else
      cmdCopyF128.Enabled = True
      cmdAddDesc.Enabled = True
      If grdData3.ItemCount > 0 Then
         cmdEditDesc.Enabled = True
         cmdDelDesc.Enabled = True
      Else
         cmdEditDesc.Enabled = False
         cmdDelDesc.Enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDesc")
   err.Raise gErrhandler.LastErrNo, "SetDesc", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEditDesc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If DescMode = Add Then
      If Not Validate_DescDetail Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridDesc(True)
      Call ClearDataDesc_Detail
      txtPartOrder.Text = CStr(mCArray3.ItemCount + 1)
      txtJobOrder.Text = CStr(mCArray3.ItemCount + 1)
      mLock.UnlockUI
      If optParts.Enabled Then
         optParts.value = True
         optParts.SetFocus
      End If
      grdData1.Enabled = False
      GoTo BEFORE_EXIT
   End If

   '************** Mode Edit **********
   If Not Validate_DescDetail Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridDesc(False)
   grdData1.Enabled = True

BEFORE_EXIT:
   Call SumPrice
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDesc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_DescDetail() As Boolean
On Error GoTo ErrHandle
Dim temp As String
Dim i As Long
Dim blnHaveSelect As Boolean

   Validate_DescDetail = False

   If Not ValidateDataDesc Then
      GoTo BEFORE_EXIT
   End If
   
   If DescMode = Add Then
      
      If optParts.value = True Then
         blnHaveSelect = False
         temp = Trim$(txtPart_Service_Private_Desc.Text)
         For i = 1 To mCArray3.ItemCount
            If mCArray3.data(i, CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_PART_NAME And _
               mCArray3.data(i, CONST_DESC_SERVICE_PRIVATE_DESC) = temp Then
               blnHaveSelect = True
               Exit For
            End If
         Next i
         If blnHaveSelect = True Then
            MsgBox GetMsg(Duplicate_Data, "ชื่ออะไหล่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtPart_Service_Private_Desc.Enabled Then txtPart_Service_Private_Desc.SetFocus
            GoTo BEFORE_EXIT
         End If
      Else
         blnHaveSelect = False
         temp = Trim$(txtJob_Service_Private_Desc.Text)
         For i = 1 To mCArray3.ItemCount
            If mCArray3.data(i, CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_REPAIR_NAME And _
               mCArray3.data(i, CONST_DESC_SERVICE_PRIVATE_DESC) = temp Then
               blnHaveSelect = True
               Exit For
            End If
         Next i
         If blnHaveSelect = True Then
            MsgBox GetMsg(Duplicate_Data, "รายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtJob_Service_Private_Desc.Enabled Then txtJob_Service_Private_Desc.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   Validate_DescDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DescDetail")
   err.Raise gErrhandler.LastErrNo, "Validate_DescDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateDataDesc() As Boolean
On Error GoTo ErrHandle

   Dim Index As Integer
   
   ValidateDataDesc = False
   
   If optParts.value = True Then      '****** อะไหล่
      If Len(Trim$(txtPartOrder.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPartOrder.Enabled Then
            txtPartOrder.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(txtEqSystemCode(0).Text) <> 0 Then
         If Not GetEq_System(txtEqSystemCode(0).Text, 0) Then
            Me.Enabled = True
            If txtEqSystemCode(0).Enabled Then
               txtEqSystemCode(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Else
         MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtEqSystemCode(0).Enabled Then
            txtEqSystemCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   
      If Len(Trim$(txtPart_Service_Private_Desc.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่ออะไหล่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_Service_Private_Desc.Enabled Then
            txtPart_Service_Private_Desc.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtPartPrice.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ราคารวม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPartPrice.Enabled Then
            txtPartPrice.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
'      If CDbl(Format_Number(txtPartPrice.Text, 2, False)) <= 0 Then
'         MsgBox GetMsg(Invalid_Data, "ราคารวม"), vbExclamation, MSG_TITLE_EXCLAMATION
'         mLock.UnlockUI
'         If txtPartPrice.Enabled Then txtPartPrice.SetFocus
'         GoTo BEFORE_EXIT
'      End If
         
      If Len(Trim$(txtPart_Total.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "จำนวนที่ส่งไป"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_Total.Enabled Then
            txtPart_Total.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else     '***** รายการซ่อม
      If Len(Trim$(txtJobOrder.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtJobOrder.Enabled Then
            txtJobOrder.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(txtEqSystemCode(1).Text) <> 0 Then
         If Not GetEq_System(txtEqSystemCode(1).Text, 1) Then
            Me.Enabled = True
            If txtEqSystemCode(1).Enabled Then
               txtEqSystemCode(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Else
         MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtEqSystemCode(1).Enabled Then
            txtEqSystemCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   
      If Len(Trim$(txtJob_Service_Private_Desc.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "รายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtJob_Service_Private_Desc.Enabled Then
            txtJob_Service_Private_Desc.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtJobPrice.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ราคา"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtJobPrice.Enabled Then
            txtJobPrice.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
'      If CDbl(Format_Number(txtJobPrice.Text, 2, False)) <= 0 Then
'         MsgBox GetMsg(Invalid_Data, "ราคา"), vbExclamation, MSG_TITLE_EXCLAMATION
'         mLock.UnlockUI
'         If txtJobPrice.Enabled Then txtJobPrice.SetFocus
'         GoTo BEFORE_EXIT
'      End If
      
      If mskJobFinish_Date.Text = gConstMskDate Then
         MsgBox GetMsg(Missing_Data, "วันที่แล้วเสร็จ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskJobFinish_Date.Enabled Then
            mskJobFinish_Date.SetFocus
         End If
         GoTo BEFORE_EXIT:
      Else
         If Not Validate_Date(mskJobFinish_Date.Text, True, , "วันที่แล้วเสร็จ") Then
            Me.Enabled = True
            If mskJobFinish_Date.Enabled And mskJobFinish_Date.Visible Then
               mskJobFinish_Date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End If
   
   End If
   
   ValidateDataDesc = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataDesc")
   err.Raise gErrhandler.LastErrNo, "ValidateDataDesc", gErrhandler.LastErrMsg
End Function

Private Sub Add_Data_To_GridDesc(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim temp As String
Dim iRow As Long
Dim pData(CONST_DESC_COL_COUNT) As String

   If optParts.value = True Then
      pData(CONST_DESC_PART_ORDER) = txtPartOrder.Text
      pData(CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_PART_NAME
      pData(CONST_DESC_SERVICE_PRIVATE_DESC) = txtPart_Service_Private_Desc.Text
      pData(CONST_DESC_PART_NO) = txtPart_No.Text
      pData(CONST_DESC_PART_QUANTITY) = Format_Number(txtPart_Total.Text, 0, True)
      pData(CONST_DESC_PART_CODE) = txtPart_Code.Text
      pData(CONST_DESC_PRICE) = Format_Number(txtPartPrice.Text, 2, True)
      pData(CONST_DESC_FINISH_DATE) = ""
      pData(CONST_DESC_EQ_SYSTEM_ID) = txtEqSystemCode(0).tag
      pData(CONST_DESC_EQ_SYSTEM_CODE) = txtEqSystemCode(0).Text
      pData(CONST_DESC_EQ_SYSTEM_NAME) = txtEqSystemName(0).Text
   Else
      pData(CONST_DESC_PART_ORDER) = txtJobOrder.Text
      pData(CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_REPAIR_NAME
      pData(CONST_DESC_SERVICE_PRIVATE_DESC) = txtJob_Service_Private_Desc.Text
      pData(CONST_DESC_PRICE) = Format_Number(txtJobPrice.Text, 2, True)
      If mskJobFinish_Date.Text <> gConstMskDate Then
         pData(CONST_DESC_FINISH_DATE) = mskJobFinish_Date.Text
      Else
         pData(CONST_DESC_FINISH_DATE) = ""
      End If
      pData(CONST_DESC_PART_NO) = ""
      pData(CONST_DESC_PART_QUANTITY) = ""
      pData(CONST_DESC_PART_CODE) = ""
      pData(CONST_DESC_EQ_SYSTEM_ID) = txtEqSystemCode(1).tag
      pData(CONST_DESC_EQ_SYSTEM_CODE) = txtEqSystemCode(1).Text
      pData(CONST_DESC_EQ_SYSTEM_NAME) = txtEqSystemName(1).Text
   End If
   Call SortOrder(blnAdd, pData(CONST_DESC_PART_ORDER))
   
   If blnAdd Then
      mCArray3.Add pData
      mCGridEx3.Rebind
      grdData3.row = grdData3.ItemCount
   Else
      iRow = grdData3.row
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_ORDER) = pData(CONST_DESC_PART_ORDER)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_FLAG_PART) = pData(CONST_DESC_FLAG_PART)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_SERVICE_PRIVATE_DESC) = pData(CONST_DESC_SERVICE_PRIVATE_DESC)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_NO) = pData(CONST_DESC_PART_NO)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_QUANTITY) = pData(CONST_DESC_PART_QUANTITY)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_CODE) = pData(CONST_DESC_PART_CODE)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PRICE) = pData(CONST_DESC_PRICE)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_FINISH_DATE) = pData(CONST_DESC_FINISH_DATE)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_EQ_SYSTEM_ID) = pData(CONST_DESC_EQ_SYSTEM_ID)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_EQ_SYSTEM_CODE) = pData(CONST_DESC_EQ_SYSTEM_CODE)
      mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_EQ_SYSTEM_NAME) = pData(CONST_DESC_EQ_SYSTEM_NAME)
'      mCGridEx3.RefreshRowIndex (grdData3.row)
      mCGridEx3.Rebind  'Rebind เพราะ มีการเปลี่ยนแปลงลำดับทั้ง Grid
      grdData3.row = iRow
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridDesc")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridDesc", gErrhandler.LastErrMsg
End Sub

Private Sub SortOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle
Dim i As Long

sNewOrder = Format_Number(sNewOrder, 0, False)

If blnAdd Then   ' ############# จากการเพิ่ม
   If mCArray3.ItemCount = 0 Then  ' ไม่มีเลย
      Exit Sub  ' ใช้ได้เลย
   ElseIf (mCArray3.ItemCount < Val(sNewOrder)) And _
          ((Val(sNewOrder) - mCArray3.ItemCount) = 1) Then     'ถ้าแถวใหม่มากกว่าอยู่ 1 ลำดับ ok
      Exit Sub  ' ใช้ได้เลย
   End If
      
Else ' ############# จาการแก้ไข
   
   If Val(Format_Number(mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_ORDER), 0, False)) _
      = Val(sNewOrder) Then Exit Sub  ' ถ้าแก้แถวเดียวกันไม่ต้องทำไร
  
End If

'################# step check ###########################
If Val(sNewOrder) = 1 Then  ' แทรกลำดับที่1
   Call InsertFirstOrder(blnAdd, sNewOrder)
ElseIf Val(sNewOrder) = mCArray3.ItemCount Then   ' แทรกลำดับที่สุดท้าย
   Call InsertLastOrder(blnAdd, sNewOrder)
Else  'แทรกลำดับใดๆ
   Call InsertOtherOrder(blnAdd, sNewOrder)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SortOrder")
   err.Raise gErrhandler.LastErrNo, "SortOrder", gErrhandler.LastErrMsg
End Sub

Private Sub InsertFirstOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle
Dim i As Long
Dim sOrderOld As String, sOrderChange As String
'############### แทรกลำดับที่1
If blnAdd Then
   For i = 1 To mCArray3.ItemCount
         If Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) >= Val(sNewOrder) Then
            If Not (Not blnAdd And Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) = mCArray3.ItemCount) Then
               'เฉพาะ case แก้ไขที่ลำดับที่เป็นลำดับสุดท้ายไม่ทำ
               '#### มากกว่าหรือเท่ากับลำดับที่จะเพิ่มก็ให้ขยับขึ้น 1
               sOrderOld = mCArray3.data(i, CONST_DESC_PART_ORDER)
               mCArray3.data(i, CONST_DESC_PART_ORDER) = Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) + 1
               '##### เช็ด grid เทียบเท่าว่ามีป่ะถ้ามีให้ขยับด้วย
               'Call Change_Order_Grid_Compare(sOrderOld, mCArray3.data(i, CONST_DESC_PART_ORDER))
            End If
         End If
   Next
Else
   sOrderChange = Format_Number(mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_ORDER), 0, False)
   Call Edit_Change_Order(sOrderChange, sNewOrder)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertFirstOrder")
   err.Raise gErrhandler.LastErrNo, "InsertFirstOrder", gErrhandler.LastErrMsg
End Sub

'Private Sub Change_Order_Grid_Compare(ByVal iOrderOld As String, ByVal iOrderChange As String)
'On Error GoTo ErrHandle
'Dim iRowOld As Long
'Dim iRowNew As Long
'Dim i As Long
'
'iRowOld = -1
'iRowNew = -1
'
'For i = 1 To mCArray3.ItemCount
'   If val(mCArray3.data(i, CONST_DESC_PART_ORDER)) = val(iOrderOld) Then
'      iRowOld = i
'   ElseIf val(mCArray3.data(i, CONST_DESC_PART_ORDER)) = val(iOrderChange) Then
'      iRowNew = i
'   End If
'   If iRowOld >= 0 And iRowNew >= 0 Then
'      Exit For
'   End If
'Next
'mCArray3.data(iRowOld, CONST_DESC_PART_ORDER) = iOrderChange
''mCArray3.data(iRowNew, CONST_DESC_PART_ORDER) = iOrderOld
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Change_Order_Grid_Compare")
'   err.Raise gErrhandler.LastErrNo, "Change_Order_Grid_Compare", gErrhandler.LastErrMsg
'End Sub

Private Sub InsertLastOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle
Dim iRow As Long, i As Long
Dim sOrderOld As String, sOrderChange As String

If blnAdd Then 'เพิ่ม
   '############### แทรกลำดับที่สุดท้าย
   iRow = mCArray3.FindItem(CONST_DESC_PART_ORDER, sNewOrder)
   If iRow > 0 Then
      '#### เท่ากับลำดับที่จะเพิ่มก็ให้ขยับขึ้น 1
      sOrderOld = mCArray3.data(iRow, CONST_DESC_PART_ORDER)
      mCArray3.data(iRow, CONST_DESC_PART_ORDER) = Val(Format_Number(mCArray3.data(iRow, CONST_DESC_PART_ORDER), 0, False)) + 1
      '##### เช็ด grid เทียบเท่าว่ามีป่ะถ้ามีให้ขยับด้วย
      'Call Change_Order_Grid_Compare(sOrderOld, mCArray3.data(iRow, CONST_DESC_PART_ORDER))
      
   End If
Else 'แก้ไข
   sOrderChange = Format_Number(mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_ORDER), 0, False)
   Call Edit_Change_Order(sOrderChange, sNewOrder)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertLastOrder")
   err.Raise gErrhandler.LastErrNo, "InsertLastOrder", gErrhandler.LastErrMsg
End Sub

Private Sub Edit_Change_Order(ByVal sOrderChange As String, ByVal sNewOrder As String)
On Error GoTo ErrHandle
Dim i As Long
Dim iCurrentRow As Long
Dim sOldOrder As String

iCurrentRow = grdData3.RowIndex(grdData3.row)

If Val(sNewOrder) > Val(sOrderChange) Then 'ลำดับที่ใหม่มากกว่าลำดับเดิม
   For i = 1 To mCArray3.ItemCount
      If iCurrentRow <> i Then
         If (Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) > Val(sOrderChange)) _
            And (Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) <= Val(sNewOrder)) Then 'ตัวนั้นต้องมากกว่าลำดับตำแหน่งที่เปลี่ยนและต้องน้อยกว่าเท่ากับลำดับใหม่
            
            sOldOrder = Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)
            mCArray3.data(i, CONST_DESC_PART_ORDER) = Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) - 1
            'Call Change_Order_Grid_Compare(sOldOrder, mCArray3.data(i, CONST_DESC_PART_ORDER))
            
         End If
      Else
         sOldOrder = Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)
         'Call Change_Order_Grid_Compare(sOldOrder, sNewOrder)
      End If
   Next
ElseIf Val(sNewOrder) < Val(sOrderChange) Then 'ลำดับที่ใหม่น้อยกว่าลำดับเดิม

   For i = 1 To mCArray3.ItemCount
      If iCurrentRow <> i Then
         If Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) < Val(sOrderChange) _
            And (Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) >= Val(sNewOrder)) Then 'ตัวนั้นต้องน้อยกว่าลำดับตำแหน่งที่เปลี่ยนและต้องมากกว่าเท่ากับลำดับใหม่
            
            sOldOrder = Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)
            mCArray3.data(i, CONST_DESC_PART_ORDER) = Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) + 1
            'Call Change_Order_Grid_Compare(sOldOrder, mCArray3.data(i, CONST_DESC_PART_ORDER))
            
         End If
      Else
         sOldOrder = Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)
         'Call Change_Order_Grid_Compare(sOldOrder, sNewOrder)
      End If
   Next

Else 'ลำดับที่ใหม่เท่ากับลำดับเดิม
   '-----------
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Edit_Change_Order")
   err.Raise gErrhandler.LastErrNo, "Edit_Change_Order", gErrhandler.LastErrMsg
End Sub

Private Sub InsertOtherOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle
Dim i As Long
Dim sOrderOld As String, sOrderCurrent As String
Dim sOrderChange As String
'############### แทรกลำดับที่ใดๆ
If blnAdd Then
   For i = 1 To mCArray3.ItemCount
      sOrderCurrent = Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)
      If Val(sOrderCurrent) >= Val(sNewOrder) Then
         '#### มากกว่าหรือเท่ากับลำดับที่จะเพิ่มก็ให้ขยับขึ้น 1
         sOrderOld = mCArray3.data(i, CONST_DESC_PART_ORDER)
         mCArray3.data(i, CONST_DESC_PART_ORDER) = Val(Format_Number(mCArray3.data(i, CONST_DESC_PART_ORDER), 0, False)) + 1
         '##### เช็ด grid เทียบเท่าว่ามีป่ะถ้ามีให้ขยับด้วย
         'Call Change_Order_Grid_Compare(sOrderOld, mCArray3.data(i, CONST_DESC_PART_ORDER))
      Else
         '----- น้อยกว่าคงเดิม
      End If
   Next
Else
   sOrderChange = Format_Number(mCArray3.data(grdData3.RowIndex(grdData3.row), CONST_DESC_PART_ORDER), 0, False)
   Call Edit_Change_Order(sOrderChange, sNewOrder)
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertOtherOrder")
   err.Raise gErrhandler.LastErrNo, "InsertOtherOrder", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEqSystem_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectEqSystem(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqSystem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
On Error GoTo ErrHandle

  Dim i As Long
  Dim sCondition As String
  Dim sFileName As String
  Dim ColumnName(0 To 3) As String
  Dim eData() As String
  Set mCArrayExp = New CGrdArray
  Call mCArrayExp.init(4)
    
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtToFile.Text = gAppPathReport & "EA2_รายละเอียดของงานที่ทำ.csv"
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtToFile.Text) <> "" Then
         If Not ValidateFileName(txtToFile.Text) Then
            mLock.UnlockUI
            GoTo BEFORE_EXIT
         End If
   Else
         Call GetResMsg(0, GetMsg(Missing_Data, " ที่อยู่ไฟล์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
   End If
   
   sFileName = Trim$(txtToFile.Text)
   
   ColumnName(0) = "ลำดับที่"
   ColumnName(1) = "รายละเอียดของงานที่ทำ"
   ColumnName(2) = "ระบบ"
   ColumnName(3) = "รหัสบริการ"
     
   For i = 1 To mCArray1.ItemCount
     ReDim eData(4) As String
     ReDim eData(0 To 4) As String
     If Len(Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))) <> 0 Then
          eData(CONST_REPAIR_NUMBER) = Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))
          eData(CONST_REPAIR_DESC) = Trim$(mCArray1.data(i, CONST_REPAIR_DESC))
          eData(CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_CODE))
          eData(CONST_REPAIR_SERVICE_CODE) = Trim$(mCArray1.data(i, CONST_REPAIR_SERVICE_CODE))
          mCArrayExp.Add eData
     End If
   Next i
   
   
   If Not ExportFile.ExportFile(sFileName, ColumnName, mCArrayExp) Then GoTo BEFORE_EXIT
   MsgBox "นำลงไฟล์ข้อมูลเรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdJobFinish_Date_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskJobFinish_Date)
   With mskJobFinish_Date
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdJobFinish_Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP405_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectP405 Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP601_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectP405() As Boolean
On Error GoTo ErrHandle

   SelectP405 = False
   
   frmEMSS422s.show vbModal
   If frmEMSS422s.Event_Select Then
      txtP601.Text = ""
      txtP405.Text = frmEMSS422s.REPAIR_ORDER_DOC_NO
      If Not MySearchP405 Then
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            txtMachineNo.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            txtMachineNo.Text = gConstMachineFormat8
         End If
         cboService_code.Clear
         txtMakeName.Text = ""
         txtModelName.Text = ""
         txtP601.Text = ""
         mREPAIR_ORDER_ID = ""
         txtP405.Text = ""
         GoTo BEFORE_EXIT:
      End If
      Call AddService_code
   End If
   
   SelectP405 = True

BEFORE_EXIT:
   Unload frmEMSS422s
   Exit Function
ErrHandle:
   Unload frmEMSS422s
   Call gErrhandler.LogError(MODULE_NAME, "SelectP405")
   err.Raise gErrhandler.LastErrNo, "SelectP405", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF403
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   
   Call clsReport.AddParam(mGetServicePrivateOption, "SERVICE_OPTION")
   Call clsReport.AddParam(Trim$(txtEA2.Text), "DOC_NO")
   Call clsReport.AddParam(mSERVICE_PRIVATE_ID, "SERVICE_PRIVATE_ID")
   Call clsReport.AddParam(gUser.Org_Center, "ORG_CENTER")
   Call clsReport.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   
     
   If Not clsReport.Prints(errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdP608_Click()
 On Error GoTo ErrHandle

   Call SelectServiceTable

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdP608_Click")
   err.Raise gErrhandler.LastErrNo, "cmdP608_Click", gErrhandler.LastErrMsg
End Sub

Private Sub SelectServiceTable()
On Error GoTo ErrHandle

   Dim strID As String
   Dim strServiceOrderDetailID As String
   Dim strDocNo As String
   Dim strDohNo As String
   Dim strDohId As String
   Dim blnSelect As Boolean
   
   frmEMSS332s.show vbModal
   
      blnSelect = frmEMSS332s.gSelect
      strDocNo = frmEMSS332s.DocNo
      strServiceOrderDetailID = frmEMSS332s.ServiceTalbleDetailID
      strDohNo = frmEMSS332s.DohNo
   Unload frmEMSS332s

   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If
   
   txtP608.Text = strDocNo
   txtMachineNo.Text = strDohNo
   cboService_code.Clear
   If Len(Trim$(txtP608.Text)) > 0 Then
      If Not MySearchP608 Then
         txtP608.Text = ""
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            txtMachineNo.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            txtMachineNo.Text = gConstMachineFormat8
         End If
         cboService_code.Clear
         mSERVICE_TABLE_ID = ""
         txtMakeName.Text = ""
         txtModelName.Text = ""
         GoTo BEFORE_EXIT:
      End If
   End If
   Call AddService_code

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectServiceTable")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySearchP608() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strT As String
   Dim strD As String
   Dim ServiceStatus As String
   Dim strDohNo As String
   
   
   MySearchP608 = False
   
   strServiceName = "E3_SrhServiceTable"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO", Trim$(txtP608.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If
   
   strDohNo = txtMachineNo.Text
   If Len(strDohNo) > 0 Then
      strDohNo = Format_Machine(strDohNo, False)
   Else
      strDohNo = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strDohNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "อ้างถึงพ.6-08") Then
      GoTo BEFORE_EXIT
   End If
   
   
   ServiceStatus = Replace(SASDGetValue(gSASc, lngSout, "DOC_STATUS"), "|", "")
   
   If ServiceStatus = gReqStatus.Open Then
      txtP608.Text = Replace(SASDGetValue(gSASc, lngSout, "P608_NO"), "|", "")
      txtMachineNo.Text = Format_Machine(Replace(SASDGetValue(gSASc, lngSout, "DOH_NO"), "|", ""))
      mSERVICE_TABLE_ID = Replace(SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID"), "|", "")
      mDOH_ID = Replace(SASDGetValue(gSASc, lngSout, "DOH_ID"), "|", "")
      mSP_ID = Replace(SASDGetValue(gSASc, lngSout, "SP_ID"), "|", "")
      txtMakeName.Text = Replace(SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME"), "|", "")
      txtModelName.Text = Replace(SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME"), "|", "")
   Else
      MsgBox GetMsg(Load_Data_Fail, "ใบสั่งบริการปิดแล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT:
   End If
      
   MySearchP608 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchP608")
   err.Raise gErrhandler.LastErrNo, "MySearchP608", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errcode As Long

   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)


BEFORE_EXIT:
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

Private Sub cmdRepair_Boss_Date_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskRepair_Boss_Date)
   With mskRepair_Boss_Date
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRepair_Boss_Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReporterDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskReporterDate)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReporterDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Main2 Then
      GoTo BEFORE_EXIT:
   End If

   If Updatepage2 Then
      If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         MainMode = Ready
         Call FillDataGrdData1
         Call FillDataGrdData3
         Call SetRepairMode
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         Call SetEdit2(True)
         If mDoc_status_Procument = True Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         Else
            cmdEdit.Enabled = True
            cmdDelete.Enabled = True
         End If
      Else
'         Call SetEdit2(False)
         GoTo BEFORE_EXIT
      End If
   Else
'      Call SetEdit2(False)
      GoTo BEFORE_EXIT
   End If
   
   If DescMode = Add Then
      cmdEditDesc.Caption = "แก้ไขรายการ"
      cmdDelDesc.Caption = "ลบรายการ"
   End If
   
   Call SetTextDesc(False, True)
   
   DescMode = Initial
   optParts.Enabled = False
   optJobs.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Main2() As Boolean
On Error GoTo ErrHandle

   Validate_Main2 = False
   
   Dim totRecAmt As Double
   Dim totCloseAmt As Double
   Dim otherAmt As Double
   Dim totalAmt As Double
   
   If mSERVICE_PRIVATE_ID = "" Then
      MsgBox GetMsg(Missing_Data, "ID ใบจ้างซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEA2.Enabled Then
         txtEA2.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
'   If Len(Trim$(txtCompany_name.Text)) = 0 Then    '****** ชื่อบริษัท
'      MsgBox GetMsg(Missing_Data, "ชื่อบริษัท"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If txtCompany_name.Enabled Then
'         txtCompany_name.SetFocus
'      End If
'      GoTo BEFORE_EXIT:
'   End If

   If Trim$(mskRepair_Boss_Date.Text) <> gConstMskDate Then    '***** วันที่หัวหน้าควบคุมลงชื่อ
      If Not Validate_Date(mskRepair_Boss_Date.Text, True, , "ลงวันที่") Then
         Me.Enabled = True
         Call CtrlSetFocus(mskRepair_Boss_Date)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtElse.Text)) > 0 Then      '****** ค่าอื่นๆ
      If Val(txtElse.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "ค่าอื่นๆ"), vbExclamation, MSG_TITLE_EXCLAMATION, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtElse.Enabled Then
            txtElse.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Format$(txtElse.Text, "0.00")) > 17 Then
         MsgBox GetMsg(Invalid_Data, "ค่าอื่นๆ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtElse.Enabled Then
            txtElse.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      txtElse.Text = "0"
   End If
   
   If chkClose_Job.value = 1 Then    '******ปิดงาน
      If optRepair_Y.value = True Then     '***** ซ่อม
         If mCArray3.ItemCount < 1 Then   '***** รายการซ่อม
            Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายการซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If grdData3.Enabled Then grdData3.SetFocus
            GoTo BEFORE_EXIT:
         End If
                          
         totRecAmt = Round(Val(Format_Number(txtTotF128.Text, 2, False)), 2)
         totCloseAmt = Val(Format_Number(txtTotal.Text, 2, False))
         otherAmt = Val(Format_Number(txtElse.Text, 2, False))
         totalAmt = Round((totCloseAmt + otherAmt), 2)
         
         If (totRecAmt <> totalAmt) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "", " จำนวนเงินรวม + ค่าอื่นๆ ต้องเท่ากับ จำนวนเงินรวมตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            GoTo BEFORE_EXIT
         End If
         
         If Len(Trim$(cboCloseName_Y.Text)) = 0 Then    '****** หัวหน้าซ่อม
            MsgBox GetMsg(Missing_Data, "หัวหน้าซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboCloseName_Y.Enabled Then
               cboCloseName_Y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Trim$(mskClose_Date_Y.Text) = gConstMskDate Then    '***** วันที่ปิดงาน
            MsgBox GetMsg(Missing_Data, "วันที่ปิดงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskClose_Date_Y.Enabled Then
               mskClose_Date_Y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         Else
            If Not Validate_Date(mskClose_Date_Y.Text, True, , "วันที่ปิดงาน") Then
               Me.Enabled = True
               If mskClose_Date_Y.Enabled And mskClose_Date_Y.Visible Then
                  mskClose_Date_Y.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskStartDate, mskClose_Date_Y) < 0 Then
               MsgBox GetMsg(No_Data_Match, "วันที่ปิดงาน", "วันที่ปิดงานต้องมากกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskClose_Date_Y.Enabled And mskClose_Date_Y.Visible Then
                  mskClose_Date_Y.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Else     '******ยกเลิกการซ่อม
         If Len(Trim$(txtObstacle.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "รายละเอียดอุปสรรค"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtObstacle.Enabled Then
               txtObstacle.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If

         If Len(Trim$(cboCloseName_N.Text)) = 0 Then    '****** หัวหน้าซ่อม
            MsgBox GetMsg(Missing_Data, "หัวหน้าซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboCloseName_N.Enabled Then
               cboCloseName_N.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If

         If Trim$(mskClose_Date_N.Text) = gConstMskDate Then    '***** วันที่ปิดงาน
            MsgBox GetMsg(Missing_Data, "วันที่ปิดงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskClose_Date_N.Enabled Then
               mskClose_Date_N.SetFocus
            End If
            GoTo BEFORE_EXIT:
         Else
            If Not Validate_Date(mskClose_Date_N.Text, True, , "วันที่ปิดงาน") Then
               Me.Enabled = True
               If mskClose_Date_N.Enabled And mskClose_Date_Y.Visible Then
                  mskClose_Date_N.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskStartDate, mskClose_Date_N) < 0 Then
               MsgBox GetMsg(No_Data_Match, "วันที่ปิดงาน", "วันที่ปิดงานต้องมากกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskClose_Date_N.Enabled And mskClose_Date_N.Visible Then
                  mskClose_Date_N.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      
   Else 'ยังไม่ปิดงาน
      If mCArray3.ItemCount > 0 Then
      
         totRecAmt = Round(Val(Format_Number(txtTotF128.Text, 2, False)), 2)
         totCloseAmt = Val(Format_Number(txtTotal.Text, 2, False))
         otherAmt = Val(Format_Number(txtElse.Text, 2, False))
         totalAmt = Round((totCloseAmt + otherAmt), 2)
         
         If (totRecAmt <> totalAmt) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "", " จำนวนเงินรวมตรวจรับต้องเท่ากับจำนวนเงินรวม+ค่าอื่นๆ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Validate_Main2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Main2")
   err.Raise gErrhandler.LastErrNo, "Validate_Main2", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOC Then
      GoTo BEFORE_EXIT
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

Private Sub cmdSelectPart_Click()
On Error GoTo ErrHandle
   
   If optLubricate.value = True Then
      frmEMSS423a.FLAG_FOR_JOB = CONST_PRIVATE_FLAG_JOB_LUBRICATE
   Else
      frmEMSS423a.FLAG_FOR_JOB = CONST_PRIVATE_FLAG_JOB_REPAIR
   End If
'   If Len(mSERVICE_PRIVATE_ID) = 0 Then
'      MsgBox GetMsg(Missing_Data, "เลขที่พ.4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If txtP405.Enabled Then
'         txtP405.SetFocus
'      End If
'      GoTo BEFORE_EXIT:
'   End If
   frmEMSS423a.SERVICE_PRIVATE_ID = mSERVICE_PRIVATE_ID
   frmEMSS423a.pCArray = mCArray2
   frmEMSS423a.show vbModal
   Set mCArray2 = frmEMSS423a.pCArray
   mCGridEx2.Rebind
   Call SetPartMode
   
BEFORE_EXIT:
   Unload frmEMSS423a
   Exit Sub
ErrHandle:
   Unload frmEMSS423a
   Call gErrhandler.LogError(MODULE_NAME, "cmdMTAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdStartDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 
   Call ClickCalendar(mskStartDate)
   With mskStartDate
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdStartDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSysCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Sysytem_Code_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectID()
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strName As String
   
   frmEMSS411s.EQ_SYSTEM_LEVEL = "0"
   frmEMSS411s.show vbModal
   strID = frmEMSS411s.EQ_ID
   strCode = frmEMSS411s.EQ_Code
   strName = frmEMSS411s.EQ_Name
   Unload frmEMSS411s
   If Len(strID) = 0 Or Len(strCode) = 0 Or Len(strName) = 0 Then
      GoTo BEFORE_EXIT
   End If
   mEq_system_id = strID
   txtEq_system_id.Text = strCode
   txtEq_system_name.Text = strName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Sub

Private Sub Command1_Click()
   optLubricate.Enabled = False
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   'SmartTab2.DrawImage
   Call Refresh_Tab_Control(Me)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Add
   Call SetMainMode(MainMode)
   Call SetMode(Me, Add)
   Call SetRepairMode
   Call SetPartMode
   Call SetDescMode
   Me.Enabled = True
   If txtEA2.Enabled Then
      txtEA2.SetFocus
   End If
   cmdSelectPart.Enabled = False
   cboService_code.Clear
   
   If Not GetMainData(CONST_SERVICE_OPTION_INSERT) Then
      GoTo BEFORE_EXIT
   End If
'   If Not GetLastName Then
'      GoTo BEFORE_EXIT
'   End If
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MainMode = Edit Then
      txtEA2.Text = mDOC_NO
      If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         MainMode = Ready
         Call FillDataGrdData1
      Else
         MainMode = Initial
      End If
   Else
      MainMode = Initial
      txtEA2.Text = ""
      Call ClearStoreData
      cboService_code.Clear
   End If
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   cmdSysCode.Enabled = False
   
   If EquipMode = Add Then
      cmdEdit_Eq.Caption = "แก้ไขรายการ"
      cmdDel_Eq.Caption = "ลบรายการ"
   End If
   Call SetRepairMode
   EquipMode = Initial
   
   txtEA2.SetFocus
   mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

   MainMode = Edit
   Call SetMainMode(MainMode)
   Call SetMode(Me, Edit)
   Call SetRepairMode
   Call SetPartMode
   Call SetDescMode
   
   mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If mWarning Then
      frmEMSS400.pFromMenu = bFromMenu
      Call Openform_Child(frmEMSS400)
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If SaveAllData Then
      MainMode = Ready
      Call FillDataGrdData1
      Call FillDataGrdData3
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      cmdSysCode.Enabled = False
      Call GetMainData(CONST_SERVICE_OPTION_ENTER)
      If mDoc_status_Procument = True Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      Else
         cmdEdit.Enabled = True
         cmdDelete.Enabled = True
      End If
      If EquipMode = Add Then
         cmdEdit_Eq.Caption = "แก้ไขรายการ"
         cmdDel_Eq.Caption = "ลบรายการ"
      End If
      Call SetRepairMode
      EquipMode = Initial
   
'   Else
'      If Len(mDoc_no) > 0 Then
'         txtEA2.Text = mDoc_no
'         If Not GetMainData(CONST_SERVICE_OPTION_ENTER) Then
'            GoTo BEFORE_EXIT:
'         End If
'      End If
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

Private Function SaveAllData() As Boolean
On Error GoTo ErrHandle

   SaveAllData = False
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT:
   End If
   
   If MainMode = Add Then
      If Not InsertPage1 Then
         GoTo BEFORE_EXIT:
      End If
   ElseIf MainMode = Edit Then
      If Not Updatepage1 Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   SaveAllData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveAllData")
   err.Raise gErrhandler.LastErrNo, "SaveAllData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim temp_code As String
   Dim temp_sub As String
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   If Len(Trim$(txtEA2.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่ ใบบริการส่วนเอกชน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEA2.Enabled Then
         txtEA2.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If optLubricate.value = True Then   '****** หล่อลื่น
      If Len(Trim$(txtP608.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "เลขที่พ.6-08"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cmdP608.Enabled Then
            cmdP608.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      If Len(mSERVICE_TABLE_ID) = 0 Then
         If Len(Trim$(txtP608.Text)) > 0 Then
            If Not MySearchP608 Then
               Me.Enabled = True
               If cmdP608.Enabled Then
                  cmdP608.SetFocus
               End If
               GoTo BEFORE_EXIT:
            End If
         End If
      End If
   Else  '****** ซ่อมบำรุง
'      If Len(Trim$(txtP601.Text)) = 0 Then      '******* เลขที่ พ.6-01
'         MsgBox GetMsg(Missing_Data, "เลขที่ พ.6-01"), vbExclamation, MSG_TITLE_EXCLAMATION
'         Me.Enabled = True
'         If txtP601.Enabled Then
'            txtP601.SetFocus
'         End If
'         GoTo BEFORE_EXIT:
'      End If
      If Len(Trim$(txtP405.Text)) = 0 Then      '****** เลขที่ พ.4-05
         MsgBox GetMsg(Missing_Data, "เลขที่ พ.4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtP405.Enabled And txtP405.Visible Then
            txtP405.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If Len(mREPAIR_ORDER_ID) = 0 Then      '******* ID ใบสั่งงาน
         cboService_code.Clear
         If Len(Trim$(txtP405.Text)) > 0 Then
            If Not MySearchP405 Then
               Me.Enabled = True
               If txtP405.Enabled Then
                  txtP405.SetFocus
               End If
               GoTo BEFORE_EXIT:
            End If
            Call AddService_code
         End If
      End If
   End If

   '****** วันที่เริ่มงาน
   If Not Validate_Date(mskStartDate.Text, True, , "วันที่เริ่มงาน") Then
      Me.Enabled = True
      If mskStartDate.Enabled And mskStartDate.Visible Then
         mskStartDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ScreenMode = CONST_PRIVATE_FLAG_JOB_REPAIR Then
      If Len(mP405StartDate) > 0 Then
         If DateCompare(mP405StartDate, mskStartDate.Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่เริ่มงาน ", " วันที่เริ่มงานต้องไม่น้อยกว่าวันที่เริ่มงาน พ.4-05 (" & mP405StartDate & ")"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskStartDate.Enabled Then
               mskStartDate.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   ElseIf ScreenMode = CONST_PRIVATE_FLAG_JOB_LUBRICATE Then
      
   End If

   If Len(Trim$(txtPeriod.Text)) = 0 Then    '****** งวด
      MsgBox GetMsg(Missing_Data, "งวด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPeriod.Enabled Then
         txtPeriod.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
      
   If mCArray1.ItemCount < 1 Then
      MsgBox GetMsg(Missing_Data, "รายการที่ตรวจสอบ/ซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If grdData1.Enabled Then grdData1.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   If chkApprove.value Then
      If Len(Trim$(cboReportName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้รายงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboReportName.Enabled Then
            SmartTab2.Selected(0) = True
            cboReportName.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(txtReportPosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รายงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtReportPosition.Enabled Then
            SmartTab2.Selected(0) = True
            txtReportPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Not Validate_Date_MaskEd(mskReporterDate, "วันที่รายงาน") Then
         Me.Enabled = True
         If mskReporterDate.Enabled Then
            SmartTab2.Selected(0) = True
            mskReporterDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(cboApproveName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboApproveName.Enabled Then
            SmartTab2.Selected(0) = True
            cboApproveName.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(txtApprovePosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtApprovePosition.Enabled Then
            SmartTab2.Selected(0) = True
            txtApprovePosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Not Validate_Date_MaskEd(mskApproverDate, "วันที่อนุมัติ") Then
         Me.Enabled = True
         If mskApproverDate.Enabled Then
            SmartTab2.Selected(0) = True
            mskApproverDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If DateCompare(mskStartDate.Text, mskApproverDate.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่อนุมัติ", " วันที่อนุมัติต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskApproverDate.Enabled Then
            mskApproverDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(Trim$(cboReportName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้รายงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboReportName.Enabled Then
            SmartTab2.Selected(0) = True
            cboReportName.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(txtReportPosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รายงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtReportPosition.Enabled Then
            SmartTab2.Selected(0) = True
            txtReportPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Not Validate_Date_MaskEd(mskReporterDate, "วันที่รายงาน") Then
         Me.Enabled = True
         If mskReporterDate.Enabled Then
            SmartTab2.Selected(0) = True
            mskReporterDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'Validate Officer
   Call cls.AddCombo(cboReportName)
   Call cls.AddCombo(cboApproveName)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
'   If ScreenMode = CONST_PRIVATE_FLAG_JOB_LUBRICATE Then
   mScreenNo = "EMSS323-" & gCurrBudgetEquipType
'   ElseIf ScreenMode = CONST_PRIVATE_FLAG_JOB_REPAIR Then
'      mScreenNo = "EMSS423-" & gCurrBudgetEquipType
'   End If
   
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdEA2.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdEdit2.tag = "EDIT-CLOSE"
   
   Call InitForm_Style(Me)

   fra2.Top = fra1.Top
   fra2.Left = fra1.Left
    
   SmartTab2.AddMenu ("งานซ่อม")
   SmartTab2.AddMenu ("รายละเอียดการซ่อม/อะไหล่ที่ใช้")
   SmartTab2.ShowMenu
   SmartTab2.Selected(0) = True
   
   
   '*********InitGrid********
   Set mCArray1 = New CGrdArray
   Set mCGridEx1 = New CGridEX
   
   Call InitGrdData1
   Call InitGrdData2
   Call InitGrdData3
   
   '*********Set Button*******
   MainMode = Initial
   DescMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call SetRepairMode
   Call SetPartMode
   Call SetDescMode
   
   Call SetTabIndex
   
   lblDate23.Visible = False
   mskClose_Date_Y.Visible = False
   cmdClose_Date_Y.Visible = False
   Label22.Visible = False
   mskClose_Date_N.Visible = False
   cmdClose_Date_N.Visible = False
   
   cmdStartDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdRepair_Boss_Date.Picture = LoadResPicture("CALENDAR", 0)
   cmdReporterDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdApproverDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdClose_Date_Y.Picture = LoadResPicture("CALENDAR", 0)
   cmdClose_Date_N.Picture = LoadResPicture("CALENDAR", 0)
   cmdJobFinish_Date.Picture = LoadResPicture("CALENDAR", 0)
   txtP601.Enabled = False
   
   cboReportName.Clone = gCboOfficer
   cboReportName.LockLevel = cbsOffice
   
   cboApproveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
   
   cboRepairBossName.Clone = gCboOfficer
   cboRepairBossName.LockLevel = cbsOffice
   
   cboCloseName_Y.Clone = gCboOfficer
   cboCloseName_Y.LockLevel = cbsOffice
   
   cboCloseName_N.Clone = gCboOfficer
   cboCloseName_N.LockLevel = cbsOffice
      
   If mWarning = True Then
         If Not GetMainData(CONST_SERVICE_OPTION_SEARCH) Then GoTo BEFORE_EXIT
         
         MainMode = Ready
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         Call SetRepairMode
         Call SetDescMode
         Call AddService_code
         Call FillDataGrdData1
         Call FillDataGrdData3
         Call SumPrice
         If mDoc_status_Procument = True Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         Else
            cmdEdit.Enabled = True
            cmdDelete.Enabled = True
         End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrdData1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CGrdArray

   Call Grid_Init_Default(grdData1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดของงานที่ทำ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 8

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_REPAIR_COL_COUNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   grdData1.AllowEdit = False
   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData1")
   err.Raise gErrhandler.LastErrNo, "InitGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CGrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่พ. 1-04", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนใช้ไป", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 5

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_PART_COL_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = False
   grdData2.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData2")
   err.Raise gErrhandler.LastErrNo, "InitGrdData2", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData3()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx3 = New CGridEX
   Set mCArray3 = New CGrdArray

   Call Grid_Init_Default(grdData3, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขอะไหล่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แล้วเสร็จ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_SYSTEM_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_SYSTEM_NAME", 0, jgexAlignCenter, , , False)
   
   
   m_TotalWidth = 20

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth)
   Call mCArray3.init(CONST_DESC_COL_COUNT)
   Call mCGridEx3.InitObject(grdData3, mCArray3, , False)

   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = True
   grdData3.AllowEdit = False
'   grdData3.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData3")
   err.Raise gErrhandler.LastErrNo, "InitGrdData3", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call SmartTab2.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS423 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillDataGrdData1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_RowColChange")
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

   Call FillDataGrdData3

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



Private Sub mskClose_Date_N_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskClose_Date_N)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskClose_Date_N_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskClose_Date_Y_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskClose_Date_Y)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskClose_Date_Y_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskJobFinish_Date_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskStartDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskJobFinish_Date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRepair_Boss_Date_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskRepair_Boss_Date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRepair_Boss_Date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskStartDate_Change()
On Error GoTo ErrHandle

   If Not Validate_Date(mskStartDate.Text, True, , , False, True) Then
      txtPeriod.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtPeriod.Text = GetPeriod(mskStartDate.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskStartDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskStartDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskStartDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskStartDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskStartDate_LostFocus()
On Error GoTo ErrHandle

'   If mskStartDate.Text = gConstMskDate Then
'      GoTo BEFORE_EXIT:
'   Else
'      If Not Validate_Date(mskStartDate.Text, True, , "วันที่เริ่มงาน") Then
'         Me.enabled = True
'         If mskStartDate.enabled And mskStartDate.Visible Then
'            mskStartDate.SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      End If
'      txtPeriod.Text = GetPeriod(mskStartDate.Text)
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskStartDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optLubricate_Click()
On Error GoTo ErrHandle
   
   If optLubricate.value = False Then
      GoTo BEFORE_EXIT
   End If
   
   fraP608.Visible = True
   fraP601.Visible = False
   txtP608.Enabled = False

   cboService_code.Clear
   txtMakeName.Text = ""
   txtModelName.Text = ""
   txtP601.Text = ""
   mREPAIR_ORDER_ID = ""
   txtP405.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optLubricate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optParts_Click()
On Error GoTo ErrHandle

   fraParts.Visible = True
   fraJobs.Visible = False
   
   If chkClose_Job.Enabled = True Then
        Call SetTextDesc(True)
   Else
        Call SetTextDesc(False, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optJobs_Click()
On Error GoTo ErrHandle

   fraJobs.Visible = True
   fraParts.Visible = False
   
      If chkClose_Job.Enabled = True Then
        Call SetTextDesc(True)
   Else
        Call SetTextDesc(False, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optJobs_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRepair_Click()
On Error GoTo ErrHandle
   
   If optRepair.value = False Then
      GoTo BEFORE_EXIT
   End If
   
   fraP601.Visible = True
   fraP608.Visible = False
   txtP608.Enabled = False
   txtP608.Text = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      txtMachineNo.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      txtMachineNo.Text = gConstMachineFormat8
   End If
   cboService_code.Clear
   mSERVICE_TABLE_ID = ""
   txtMakeName.Text = ""
   txtModelName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRepair_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRepair_N_Click()
On Error GoTo ErrHandle

   fraCloseJob.Visible = False
   fraCancelJob.Visible = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRepair_N_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRepair_Y_Click()
On Error GoTo ErrHandle

   fraCloseJob.Visible = True
   fraCancelJob.Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRepair_Y_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab2_Click(Index As Integer)
On Error GoTo ErrHandle

   If Index = 0 Then
       fra1.Visible = True
       fra2.Visible = False
   ElseIf Index = 1 Then
      fra1.Visible = False
      fra2.Visible = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCompany_Addr_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCompany_Addr)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCompany_Addr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCompany_Mgr_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCompany_Mgr)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCompany_Mgr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCompany_name_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCompany_name)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCompany_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCompany_Tel_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCompany_Tel)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCompany_Tel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEA2_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim temp As String
   
   If MainMode = Ready Then
      MainMode = Initial
      Call SetMainMode(MainMode)
      Call SetMode(Me, MainMode)
      Call SetRepairMode
      Call SetDescMode
      Call ClearStoreData
      cboService_code.Clear
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEA2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEA2_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEA2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEA2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEA2_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim temp As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MainMode = Initial Or MainMode = Ready Then
      If KeyCode = vbKeyReturn Then
      
         If Not CheckKeyDown_Permission(cmdEA2.tag, KeyCode) Then
            GoTo BEFORE_EXIT
         End If
      
         cboService_code.Clear
         
         If Not GetMainData(CONST_SERVICE_OPTION_ENTER) Then GoTo BEFORE_EXIT
         
         MainMode = Ready
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         Call SetRepairMode
         Call SetDescMode
         Call AddService_code
         Call FillDataGrdData1
         Call FillDataGrdData3
         Call SumPrice
         If mDoc_status_Procument = True Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         Else
            cmdEdit.Enabled = True
            cmdDelete.Enabled = True
         End If
      Else
         mREPAIR_ORDER_ID = ""
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEA2_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetMainMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim UI As control

   Select Case Mode
   Case Enum_ScrMode.Initial
      fraTab.Enabled = True
      lblStatus.Caption = "สถานะ -"
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False: cmdEdit2.Enabled = False
      cmdExport.Enabled = False
      cmdAdd.Visible = True: cmdEdit.Visible = False
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdExport.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      cmdSave2.Visible = False: cmdCancel2.Visible = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name <> txtEA2.name Then
               UI.Locked = True
               UI.TabStop = False
               UI.Text = ""
            Else
               UI.Locked = False
               UI.TabStop = True
            End If
         ElseIf TypeOf UI Is MaskEdBox Then
            If UI.name = txtMachineNo.name Then
               UI.Enabled = False
               UI.TabStop = False
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  txtMachineNo.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  txtMachineNo.Text = gConstMachineFormat8
               End If
            Else
               UI.Enabled = False
               UI.TabStop = False
               UI.Text = gConstMskDate
            End If
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is ComboBox Then
            UI.Locked = True
            UI.TabStop = False
            UI.listindex = -1
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = False
            UI.Locked = False
            UI.TabStop = False
            UI.listindex = -1
            UI.Text = ""
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = False
            UI.TabStop = False
            UI.value = 0
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdAdd.name Or UI.name = cmdExit.name Or _
               UI.name = cmdSearch.name Or UI.name = cmdEA2.name Then
               UI.Enabled = cBoolTag(UI.tag)
            Else
               UI.Enabled = False
            End If
         End If
      Next
      If gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG Then
         optLubricate.value = True
      ElseIf gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG Then
         optRepair.value = True
      End If
      
      chkApprove.value = 0
      lblApproverDate.Visible = False
      mskApproverDate.Visible = False
      cmdApproverDate.Visible = False
      
      mCArray1.Clear
      mCGridEx1.DataClear
      mCGridEx1.Rebind

      mCArray2.Clear
      mCGridEx2.DataClear
      mCGridEx2.Rebind

      mCArray3.Clear
      mCGridEx3.DataClear
      mCGridEx3.Rebind

   Case Enum_ScrMode.Add
      fraTab.Enabled = False
      lblStatus.Caption = "สถานะ -"
      cmdAdd.Enabled = False: cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdExport.Enabled = False
      cmdAdd.Visible = True: cmdEdit.Visible = False
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdExport.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      cmdSelectPart.Enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = False
            UI.TabStop = True
            UI.Text = ""
         ElseIf TypeOf UI Is MaskEdBox Then
            If UI.name = txtMachineNo.name Then
               UI.Enabled = False
               UI.TabStop = True
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  txtMachineNo.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  txtMachineNo.Text = gConstMachineFormat8
               End If
            Else
               UI.Enabled = True
               UI.TabStop = True
               UI.Text = gConstMskDate
            End If
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is ComboBox Then
            UI.Locked = False
            UI.TabStop = True
            UI.listindex = -1
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = True
            UI.Locked = False
            UI.TabStop = True
            UI.listindex = -1
            UI.Text = ""
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdAdd.name Then
               UI.Enabled = False
            ElseIf UI.name = "cmdEA2" Then
               UI.Enabled = False
            Else
               UI.Enabled = cBoolTag(UI.tag)
            End If
         End If
      Next
      
      chkApprove.value = 0
      lblApproverDate.Visible = False
      mskApproverDate.Visible = False
      cmdApproverDate.Visible = False
      
      mCArray1.Clear
      mCGridEx1.DataClear
      mCGridEx1.Rebind

      mCArray2.Clear
      mCGridEx2.DataClear
      mCGridEx2.Rebind

      mCArray3.Clear
      mCGridEx3.DataClear
      mCGridEx3.Rebind

   Case Enum_ScrMode.Edit
      fraTab.Enabled = False
      cmdAdd.Enabled = False: cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdExport.Enabled = False
      cmdAdd.Visible = False: cmdEdit.Visible = True
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdExport.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = False
            UI.TabStop = True
'            If UI.Name = txtEA2.Name Then
'               UI.Locked = True
'               UI.TabStop = False
'            Else
'               UI.Locked = False
'               UI.TabStop = True
'            End If
         ElseIf TypeOf UI Is MaskEdBox Then
            If UI.name = txtMachineNo.name Then
               UI.Enabled = False
               UI.TabStop = True
            Else
               UI.Enabled = True
               UI.TabStop = True
            End If
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboBox Then
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = True
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is OptionButton Then
            If UI.name = optLubricate.name Or UI.name = optRepair.name Then
               UI.Enabled = False
               UI.TabStop = False
            Else
               UI.Enabled = True
               UI.TabStop = True
            End If
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdEdit.name Then
               UI.Enabled = False
            ElseIf UI.name = "cmdEA2" Then
               UI.Enabled = False
            Else
               UI.Enabled = cBoolTag(UI.tag)
            End If
         End If
      Next
      txtP608.Locked = True
      
      If chkApprove.value = 0 Then
         lblApproverDate.Visible = False
         mskApproverDate.Visible = False
         cmdApproverDate.Visible = False
      Else
         lblApproverDate.Visible = True
         mskApproverDate.Visible = True
         cmdApproverDate.Visible = True
      End If
      
   Case Enum_ScrMode.Ready
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name <> txtEA2.name Then
               UI.Locked = True
               UI.TabStop = False
            Else
               UI.Locked = False
               UI.TabStop = True
            End If
         ElseIf TypeOf UI Is MaskEdBox Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboBox Then
            UI.Locked = True
            UI.TabStop = False
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = True
            UI.Locked = True
            UI.TabStop = False
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = False
            UI.TabStop = False
'         ElseIf TypeOf UI Is OptionButton Then
'aa (100)
'Debug.Print UI.Name
'            'If UI.Name <> "optLubricate" Then
'               UI.Enabled = False
'            'End If
'aa (101)
'Debug.Print "1 Value = " & UI.Value
'Debug.Print optLubricate.Value
'            UI.TabStop = False
'Debug.Print "2 Value = " & UI.Value
'Debug.Print optLubricate.Value
         ElseIf TypeOf UI Is CommandButton Then
            UI.Enabled = False
         End If
      Next
      fraTab.Enabled = True
      cmdEA2.Enabled = cBoolTag(cmdEA2.tag)
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdExport.Enabled = True
      cmdExit.Enabled = True
      cmdAdd.Visible = True
      cmdEdit.Visible = True
      cmdDelete.Visible = True
      cmdSearch.Visible = True
      cmdPrint.Visible = True
      cmdSave.Visible = False
      cmdExport.Visible = True
      cmdCancel.Visible = False
      cmdExit.Visible = True
'      cmdEdit2.Visible = (mDocSTATUS = gReqStatus.Procument And (mPartReqStatus = "C" Or mPartReqStatus = "P" Or mPartReqStatus = "F"))
      cmdEdit2.Visible = True
      cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
      cmdSave2.Visible = False
      cmdCancel2.Visible = False
      txtP608.Locked = True
      
      optLubricate.Enabled = False
      optRepair.Enabled = False
      optJobs.Enabled = False
      optParts.Enabled = False
      optRepair_N.Enabled = False
      optRepair_Y.Enabled = False
      
      If chkApprove.value = 0 Then
         lblApproverDate.Visible = False
         mskApproverDate.Visible = False
         cmdApproverDate.Visible = False
      Else
         lblApproverDate.Visible = True
         mskApproverDate.Visible = True
         cmdApproverDate.Visible = True
      End If
   End Select
   
   Select Case ScreenMode
      Case CONST_PRIVATE_FLAG_JOB_LUBRICATE
         optLubricate.value = True
         optLubricate.Enabled = True
         optRepair.value = False
         optRepair.Enabled = False
      Case CONST_PRIVATE_FLAG_JOB_REPAIR
         optLubricate.value = False
         optLubricate.Enabled = False
         optRepair.value = True
         optRepair.Enabled = True
   End Select
   
   If optRepair.value = True Then
      txtP608.Enabled = False
   End If

   txtP608.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMainMode")
   err.Raise gErrhandler.LastErrNo, "SetMainMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetRepairMode()
On Error GoTo ErrHandle
Dim bdata As Boolean

   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdCopy.Enabled = False
      cmdAdd_Eq.Enabled = False
      cmdEdit_Eq.Enabled = False
      cmdDel_Eq.Enabled = False
      cmdSysCode.Enabled = False
      Call SetTextRepair(bdata)
   Else
      cmdCopy.Enabled = True
      cmdAdd_Eq.Enabled = True
      grdData1.Enabled = True
      If grdData1.ItemCount > 0 Then
         grdData1.Enabled = True
         grdData1.TabStop = True
         bdata = True
         cmdEdit_Eq.Enabled = True
         cmdDel_Eq.Enabled = True
         cmdSysCode.Enabled = True
         Call SetTextRepair(bdata)
      Else
         grdData1.Enabled = False
         grdData1.TabStop = False
         bdata = False
         cmdEdit_Eq.Enabled = False
         cmdDel_Eq.Enabled = False
         cmdSysCode.Enabled = False
         Call SetTextRepair(bdata)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRepairMode")
   err.Raise gErrhandler.LastErrNo, "SetRepairMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextRepair(bdata As Boolean)
On Error GoTo ErrHandle

   If bdata = False Then
      txtRepair_Desc.Locked = True
      txtEq_system_id.Locked = True
      cboService_code.Locked = True
   Else
      txtRepair_Desc.Locked = False
      txtEq_system_id.Locked = False
      cboService_code.Locked = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextRepair")
   err.Raise gErrhandler.LastErrNo, "SetTextRepair", gErrhandler.LastErrMsg
End Sub

Private Sub SetPartMode()
On Error GoTo ErrHandle

   Dim bdata As Boolean

   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdSelectPart.Enabled = False
      cmdDel_Part.Enabled = False
   Else
      cmdSelectPart.Enabled = True
      grdData2.Enabled = True
      If grdData2.ItemCount > 0 Then
         bdata = True
         cmdDel_Part.Enabled = True
      Else
         bdata = False
         cmdDel_Part.Enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPartMode")
   err.Raise gErrhandler.LastErrNo, "SetPartMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDescMode()
On Error GoTo ErrHandle
Dim bdata As Boolean

   
   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdAddDesc.Enabled = False
      cmdEditDesc.Enabled = False
      cmdDelDesc.Enabled = False
      Call SetTextDesc(bdata)
   Else
      cmdAddDesc.Enabled = True

      If grdData3.ItemCount > 0 Then
         bdata = True
         cmdEditDesc.Enabled = True
         cmdDelDesc.Enabled = True
         Call SetTextDesc(bdata)
      Else
         bdata = False
         cmdEditDesc.Enabled = False
         cmdDelDesc.Enabled = False
         Call SetTextDesc(bdata)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDescMode")
   err.Raise gErrhandler.LastErrNo, "SetDescMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   Dim i As Long

   i = 0
   optLubricate.TabIndex = i
   i = i + 1
   optRepair.TabIndex = i
   i = i + 1
   txtP608.TabIndex = i
   i = i + 1
   txtP405.TabIndex = i
   i = i + 1
   txtP126_NO_IN.TabIndex = i
   i = i + 1
   txtP126_NO_OUT.TabIndex = i
   i = i + 1
   txtEA2.TabIndex = i
   i = i + 1
   cmdEA2.TabIndex = i
   i = i + 1
   mskStartDate.TabIndex = i
   i = i + 1
   cmdStartDate.TabIndex = i
   i = i + 1

   fra1.TabIndex = i
   i = i + 1
      Frame3.TabIndex = i
      i = i + 1
         grdData1.TabIndex = i
         i = i + 1
         txtRepair_Desc.TabIndex = i
         i = i + 1
         txtEq_system_id.TabIndex = i
         i = i + 1
         cmdSysCode.TabIndex = i
         i = i + 1
         cboService_code.TabIndex = i
         i = i + 1
         cmdCopy.TabIndex = i
         i = i + 1
         cmdAdd_Eq.TabIndex = i
         i = i + 1
         cmdEdit_Eq.TabIndex = i
         i = i + 1
         cmdDel_Eq.TabIndex = i
         i = i + 1
      Frame4.TabIndex = i
      i = i + 1
         grdData2.TabIndex = i
         i = i + 1
         cmdSelectPart.TabIndex = i
         i = i + 1
         cmdDel_Part.TabIndex = i
         i = i + 1
      cmdAdd.TabIndex = i
      i = i + 1
      cmdEdit.TabIndex = i
      i = i + 1
      cmdDelete.TabIndex = i
      i = i + 1
      cmdSearch.TabIndex = i
      i = i + 1
      cmdPrint.TabIndex = i
      i = i + 1
      cmdSave.TabIndex = i
      i = i + 1
      cmdCancel.TabIndex = i
      i = i + 1
      
   fra2.TabIndex = i
   i = i + 1
      Frame1.TabIndex = i
      i = i + 1
         txtCompany_name.TabIndex = i
         i = i + 1
         txtCompany_Addr.TabIndex = i
         i = i + 1
         txtCompany_Mgr.TabIndex = i
         i = i + 1
         txtCompany_Tel.TabIndex = i
         i = i + 1
      
      Frame2.TabIndex = i
      i = i + 1
         cboRepairBossName.TabIndex = i
         i = i + 1
         mskRepair_Boss_Date.TabIndex = i
         i = i + 1
         cmdRepair_Boss_Date.TabIndex = i
         i = i + 1
      
      chkClose_Job.TabIndex = i
      i = i + 1
      optRepair_Y.TabIndex = i
      i = i + 1
      optRepair_N.TabIndex = i
      i = i + 1
      
      fraCloseJob.TabIndex = i
      i = i + 1
      cboCloseName_Y.TabIndex = i
      i = i + 1
      mskClose_Date_Y.TabIndex = i
      i = i + 1
      cmdClose_Date_Y.TabIndex = i
      i = i + 1
      
      Frame9.TabIndex = i
      i = i + 1
         grdData3.TabIndex = i
         i = i + 1
         cmdCopyF128.TabIndex = i
         i = i + 1
         optParts.TabIndex = i
         i = i + 1
         optJobs.TabIndex = i
         i = i + 1
         txtElse.TabIndex = i
         i = i + 1
         fraParts.TabIndex = i
         i = i + 1
            txtPartOrder.TabIndex = i
            i = i + 1
            txtPart_Service_Private_Desc.TabIndex = i
            i = i + 1
            txtPart_No.TabIndex = i
            i = i + 1
            txtPart_Code.TabIndex = i
            i = i + 1
            txtPart_Total.TabIndex = i
            i = i + 1
            txtPartPrice.TabIndex = i
            i = i + 1
         fraJobs.TabIndex = i
         i = i + 1
            txtJobOrder.TabIndex = i
            i = i + 1
            txtJob_Service_Private_Desc.TabIndex = i
            i = i + 1
            txtJobPrice.TabIndex = i
            i = i + 1
            mskJobFinish_Date.TabIndex = i
            i = i + 1
            cmdJobFinish_Date.TabIndex = i
            i = i + 1
         
         cmdAddDesc.TabIndex = i
         i = i + 1
         cmdEditDesc.TabIndex = i
         i = i + 1
         cmdDelDesc.TabIndex = i
         i = i + 1
      
      cmdSave2.TabIndex = i
      i = i + 1
      cmdCancel2.TabIndex = i
      i = i + 1
   
   cmdExit.TabIndex = i
   i = i + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDescMode")
   err.Raise gErrhandler.LastErrNo, "SetDescMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextDesc(bdata As Boolean, Optional bLock As Boolean = False)
On Error GoTo ErrHandle

   If bLock = True Then
      If optJobs.value = True Then
         If bdata = False Then
            txtJobOrder.Locked = True
            txtEqSystemCode(1).Locked = True
            cmdEqSystem(1).Enabled = False
            txtJob_Service_Private_Desc.Locked = True
            txtJobPrice.Locked = True
            mskJobFinish_Date.Enabled = False
            cmdJobFinish_Date.Enabled = False
         Else
            If grdData3.ItemCount > 0 Then
               optParts.Enabled = True
               optJobs.Enabled = True
               txtElse.Locked = False
               txtJobOrder.Locked = False
               txtEqSystemCode(1).Locked = False
               cmdEqSystem(1).Enabled = True
               txtJob_Service_Private_Desc.Locked = False
               txtJobPrice.Locked = False
               mskJobFinish_Date.Enabled = True
               cmdJobFinish_Date.Enabled = True
            Else
               optParts.Enabled = False
               optJobs.Enabled = False
               txtElse.Locked = True
               txtJobOrder.Locked = True
               txtEqSystemCode(1).Locked = True
               cmdEqSystem(1).Enabled = False
               txtJob_Service_Private_Desc.Locked = True
               txtJobPrice.Locked = True
               mskJobFinish_Date.Enabled = False
               cmdJobFinish_Date.Enabled = False
            End If
         End If
      Else
         If bdata = False Then
            txtPartOrder.Locked = True
            txtEqSystemCode(0).Locked = True
            cmdEqSystem(0).Enabled = False
            txtPart_Service_Private_Desc.Locked = True
            txtPartPrice.Locked = True
            txtPart_Code.Locked = True
            txtPart_No.Locked = True
            txtPart_Total.Locked = True
            txtPartPrice.Locked = True
         Else
            If grdData3.ItemCount > 0 Then
               optParts.Enabled = True
               optJobs.Enabled = True
               txtElse.Locked = False
               txtPartOrder.Locked = False
               txtEqSystemCode(0).Locked = False
               cmdEqSystem(0).Enabled = True
               txtPart_Service_Private_Desc.Locked = False
               txtPartPrice.Locked = False
               txtPart_Code.Locked = False
               txtPart_No.Locked = False
               txtPart_Total.Locked = False
               txtPartPrice.Locked = False
            Else
               optParts.Enabled = False
               optJobs.Enabled = False
               txtElse.Locked = True
               txtPartOrder.Locked = True
               txtEqSystemCode(0).Locked = True
               cmdEqSystem(0).Enabled = False
               txtPart_Service_Private_Desc.Locked = True
               txtPartPrice.Locked = True
               txtPart_Code.Locked = True
               txtPart_No.Locked = True
               txtPart_Total.Locked = True
               txtPartPrice.Locked = True
            End If
         End If
      End If
   Else
      If optJobs.value = True Then
         If bdata = False Then
            txtJobOrder.Locked = True
            txtEqSystemCode(1).Locked = True
            cmdEqSystem(1).Enabled = False
            txtJob_Service_Private_Desc.Locked = True
            txtJobPrice.Locked = True
            mskJobFinish_Date.Enabled = False
            cmdJobFinish_Date.Enabled = False
         Else
            txtJobOrder.Locked = False
            txtEqSystemCode(1).Locked = False
            cmdEqSystem(1).Enabled = True
            txtJob_Service_Private_Desc.Locked = False
            txtJobPrice.Locked = False
            mskJobFinish_Date.Enabled = True
            cmdJobFinish_Date.Enabled = True
         End If
      Else
         If bdata = False Then
            txtPartOrder.Locked = True
            txtEqSystemCode(0).Locked = True
            cmdEqSystem(0).Enabled = False
            txtPart_Service_Private_Desc.Locked = True
            txtPartPrice.Locked = True
            txtPart_Code.Locked = True
            txtPart_No.Locked = True
            txtPart_Total.Locked = True
            txtPartPrice.Locked = True
         Else
            txtPartOrder.Locked = False
            txtEqSystemCode(0).Locked = False
            cmdEqSystem(0).Enabled = True
            txtPart_Service_Private_Desc.Locked = False
            txtPartPrice.Locked = False
            txtPart_Code.Locked = False
            txtPart_No.Locked = False
            txtPart_Total.Locked = False
            txtPartPrice.Locked = False
         End If
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextRepair")
   err.Raise gErrhandler.LastErrNo, "SetTextRepair", gErrhandler.LastErrMsg
End Sub

Private Function ListIndexID(Combo1 As ComboBox) As Long
On Error GoTo ErrHandle
   Dim pData As Long
   
   If Combo1.listindex = -1 Then
      pData = FindStringIndex(Combo1, Combo1.Text, True)
   Else
      pData = Combo1.listindex
   End If
   ListIndexID = pData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListIndexID")
   err.Raise gErrhandler.LastErrNo, "ListIndexID", gErrhandler.LastErrMsg
End Function

Private Function GetMainData(GetOption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim change_engine As String
Dim temp As String
Dim selFormatMask As String
Dim Rep_code As String
Dim Rep_name As String
Dim strForJob As String
Dim i As Long

   GetMainData = False

   mCArray1.Clear
   mCGridEx1.DataClear
   mCGridEx1.Rebind

   mCArray2.Clear
   mCGridEx2.DataClear
   mCGridEx2.Rebind

   mCArray3.Clear
   mCGridEx3.DataClear
   mCGridEx3.Rebind
   
   mDoc_status_Procument = False
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   mGetServicePrivateOption = GetOption '27/4/2004

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", GetOption) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", ScreenMode) Then GoTo BEFORE_EXIT
   
   Select Case GetOption
   Case CONST_SERVICE_OPTION_ENTER
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtEA2.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_ID", mSERVICE_PRIVATE_ID) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_INSERT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   End Select
   
   
   If GetOption = CONST_SERVICE_OPTION_INSERT Then
      If Not CallService(gSASc, "E4_GetLastServicePrivate", pSASD, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then
         GoTo BEFORE_EXIT
      End If
      
      cboReportName.Text = SASDGetValue(gSASc, rcode, "REPORT_NAME")
      txtReportPosition.Text = SASDGetValue(gSASc, rcode, "REPORT_POSITION")
      cboApproveName.Text = SASDGetValue(gSASc, rcode, "APPROVE_NAME")
      txtApprovePosition.Text = SASDGetValue(gSASc, rcode, "APPROVE_POSITION")
      cboRepairBossName.Text = SASDGetValue(gSASc, rcode, "REPAIR_BOSS_NAME")
      cboCloseName_Y.Text = SASDGetValue(gSASc, rcode, "CLOSE_NAME")
      cboCloseName_N.Text = SASDGetValue(gSASc, rcode, "CLOSE_NAME")
   Else
      If Not CallService(gSASc, "E4_GetServicePrivate", pSASD, rcode) Then
         GoTo BEFORE_EXIT
      End If
   
      If Not SASDShow_Return_Get(gSASc, rcode) Then
         GoTo BEFORE_EXIT
      End If

      mSERVICE_PRIVATE_ID = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_ID")
      txtEA2.Text = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_DOC_NO")
      
      strForJob = gSASc.SASDGetValue(rcode, "FLAG_FOR_JOB")
      
      If SystemCode = CONST_SYSTEM_CODE_E3 And strForJob <> CONST_SYSTEM_CODE_E3 Then
         MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานบริการหล่อลื่น เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      ElseIf SystemCode = CONST_SYSTEM_CODE_E4 And strForJob <> CONST_SYSTEM_CODE_E4 Then
         MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานซ่อมบำรุง เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      Select Case strForJob
      Case CONST_PRIVATE_FLAG_JOB_LUBRICATE
         fraP608.Visible = True
         fraP601.Visible = False
         optLubricate.value = True
         optRepair.value = False
         mSERVICE_TABLE_ID = gSASc.SASDGetValue(rcode, "SERVICE_TABLE_ID")
         txtP608.Text = gSASc.SASDGetValue(rcode, "SERVICE_TABLE_DOC_NO")
      Case CONST_PRIVATE_FLAG_JOB_REPAIR
         fraP601.Visible = True
         fraP608.Visible = False
         optRepair.value = True
         optLubricate.value = False
         txtP405.Text = gSASc.SASDGetValue(rcode, "REPAIR_ORDER_DOC_NO")
         mP405StartDate = SASDGetValue(gSASc, rcode, "REPAIR_ORDER_START_DATE")
         mP405StartDate = SmartIIf(Len(mP405StartDate) = 0, "", ThaiDate(mP405StartDate))
         mREPAIR_REQ_ID = gSASc.SASDGetValue(rcode, "REPAIR_REQ_ID")
         txtP601.Text = gSASc.SASDGetValue(rcode, "REPAIR_REQ_DOC_NO")
         mREPAIR_ORDER_ID = gSASc.SASDGetValue(rcode, "REPAIR_ORDER_ID")
      End Select
      
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      
      mDOC_NO = Trim$(txtEA2.Text)
      
      mDOH_ID = gSASc.SASDGetValue(rcode, "DOH_ID")
      txtMachineNo.Text = FormatMask(gSASc.SASDGetValue(rcode, "DOH_NO"), selFormatMask)
   
      mEQ_MAKE_CODE = gSASc.SASDGetValue(rcode, "EQ_MAKE_CODE")
      txtMakeName.Text = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")
      mEQ_MODEL_CODE = gSASc.SASDGetValue(rcode, "EQ_MODEL_CODE")
      txtModelName.Text = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME")
      mSP_ID = gSASc.SASDGetValue(rcode, "SP_ID")
      mSP_DESC = gSASc.SASDGetValue(rcode, "SP_DESC")
      mOrg_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
      mORG_CODE_SCODE = gSASc.SASDGetValue(rcode, "ORG_CODE_SCODE")
      mOrg_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
      
      temp = gSASc.SASDGetValue(rcode, "START_DATE")
      If Len(temp) > 0 Then
         mskStartDate.Text = UserDateToThai(temp)
      Else
         mskStartDate.Text = gConstMskDate
      End If
      
      txtPeriod.Text = gSASc.SASDGetValue(rcode, "PERIOD")
      txtP126_NO_IN.Text = gSASc.SASDGetValue(rcode, "P126_NO_IN")
      txtP126_NO_OUT.Text = gSASc.SASDGetValue(rcode, "P126_NO_OUT")
      txtCreate_User.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
      txtCreate_Date.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
      txtUpdate_User.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
      txtUpdate_Date.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
      txtCompany_name.Text = gSASc.SASDGetValue(rcode, "COMPANY_NAME")
      txtCompany_Addr.Text = gSASc.SASDGetValue(rcode, "COMPANY_ADDR")
      txtCompany_Tel.Text = gSASc.SASDGetValue(rcode, "COMPANY_TEL")
      txtCompany_Mgr.Text = gSASc.SASDGetValue(rcode, "COMPANY_MGR")
      cboRepairBossName.Text = gSASc.SASDGetValue(rcode, "REPAIR_BOSS_NAME")
      temp = gSASc.SASDGetValue(rcode, "REPAIR_BOSS_DATE")
      If Len(temp) > 0 Then
         mskRepair_Boss_Date.Text = UserDateToThai(temp)
      Else
         mskRepair_Boss_Date.Text = gConstMskDate
      End If
      
      txtElse.Text = Format_Number(gSASc.SASDGetValue(rcode, "OTHER_PRICE"), 2, True)
      mPartReqDesc = gSASc.SASDGetValue(rcode, "PART_REQ_DESC")
      
      cboReportName.Text = SASDGetValue(gSASc, rcode, "REPORT_NAME")
      txtReportPosition.Text = SASDGetValue(gSASc, rcode, "REPORT_POSITION")
      If SASDGetValue(gSASc, rcode, "REPORT_DATE") <> "" Then
         mskReporterDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "REPORT_DATE"))
      End If
      
      If SASDGetValue(gSASc, rcode, "FLAG_APPROVE") = "Y" Then
         chkApprove.value = 1
      Else
         chkApprove.value = 0
      End If
      
      Call chkApprove_Click
      
      cboApproveName.Text = SASDGetValue(gSASc, rcode, "APPROVE_NAME")
      txtApprovePosition.Text = SASDGetValue(gSASc, rcode, "APPROVE_POSITION")
      If SASDGetValue(gSASc, rcode, "APPROVE_DATE") <> "" Then
         mskApproverDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "APPROVE_DATE"))
      End If
      
      cboCloseName_Y.Text = gSASc.SASDGetValue(rcode, "CLOSE_NAME")
      cboCloseName_N.Text = gSASc.SASDGetValue(rcode, "CLOSE_NAME")
      
      mDocSTATUS = SASDGetValue(gSASc, rcode, "DOC_STATUS")
      Select Case mDocSTATUS
      Case gReqStatus.Procument
         mDoc_status_Procument = True
         chkClose_Job.value = 0
         lblStatus.Caption = "สถานะ - " & GetDocStatus("E", gReqStatus.Procument, mPartReqDesc)
         txtObstacle.Text = ""
         mskClose_Date_N.Text = gConstMskDate
         mskClose_Date_Y.Text = gConstMskDate
         
         fraCloseJob.Visible = True
         fraCancelJob.Visible = False
         lblDate23.Visible = False
         mskClose_Date_Y.Visible = False
         cmdClose_Date_Y.Visible = False
         Label22.Visible = False
         mskClose_Date_N.Visible = False
         cmdClose_Date_N.Visible = False
         
      Case gReqStatus.Open    '*****ยังไม่ปิดงาน
         chkClose_Job.value = 0
         lblStatus.Caption = "สถานะ - " & GetDocStatus("E", gReqStatus.Open, mPartReqDesc)
         txtObstacle.Text = ""
         mskClose_Date_N.Text = gConstMskDate
         mskClose_Date_Y.Text = gConstMskDate
         
         fraCloseJob.Visible = True
         fraCancelJob.Visible = False
         lblDate23.Visible = False
         mskClose_Date_Y.Visible = False
         cmdClose_Date_Y.Visible = False
         Label22.Visible = False
         mskClose_Date_N.Visible = False
         cmdClose_Date_N.Visible = False
         
      Case gReqStatus.Close    '*****ปิดงาน
         mDoc_status_Procument = True
         chkClose_Job.value = 1
         lblStatus.Caption = "สถานะ - " & GetDocStatus("E", gReqStatus.Close, mPartReqDesc)
         
         Select Case gSASc.SASDGetValue(rcode, "FLAG_OBSTACLE")
         Case "Y"
            fraCloseJob.Visible = False
            fraCancelJob.Visible = True
            optRepair_N.value = True
            txtObstacle.Text = gSASc.SASDGetValue(rcode, "OBSTACLE")
            cboCloseName_N.Text = gSASc.SASDGetValue(rcode, "CLOSE_NAME")
            
            lblDate23.Visible = True
            mskClose_Date_Y.Visible = True
            cmdClose_Date_Y.Visible = True
            Label22.Visible = True
            mskClose_Date_N.Visible = True
            cmdClose_Date_N.Visible = True
            
            temp = gSASc.SASDGetValue(rcode, "CLOSE_DATE")
            If Len(temp) > 0 Then
               mskClose_Date_N.Text = UserDateToThai(temp)
            Else
               mskClose_Date_N.Text = gConstMskDate
            End If
         Case "N"
            fraCloseJob.Visible = True
            fraCancelJob.Visible = False
            optRepair_Y.value = True
            cboCloseName_Y.Text = gSASc.SASDGetValue(rcode, "CLOSE_NAME")
            temp = gSASc.SASDGetValue(rcode, "CLOSE_DATE")
            
            lblDate23.Visible = True
            mskClose_Date_Y.Visible = True
            cmdClose_Date_Y.Visible = True
            Label22.Visible = True
            mskClose_Date_N.Visible = True
            cmdClose_Date_N.Visible = True
            
            If Len(temp) > 0 Then
               mskClose_Date_Y.Text = UserDateToThai(temp)
            Else
               mskClose_Date_Y.Text = gConstMskDate
            End If
         End Select
         
      Case gReqStatus.Approve
         lblStatus.Caption = "สถานะ - " & GetDocStatus("E", gReqStatus.Approve, mPartReqDesc)
         chkApprove.value = 1
         mskApproverDate.Visible = True
      End Select
      
      If chkClose_Job.value = 1 Then
         optRepair_Y.Visible = True
         optRepair_N.Visible = True
      Else
         optRepair_Y.Visible = False
         optRepair_N.Visible = False
      End If
      
      txtTotF128.Text = Format_Number(SASDGetValue(gSASc, rcode, "TOT_REC_PRICE"))
      mPartReqStatus = SASDGetValue(gSASc, rcode, "REQ_STATUS")
   
      '***************GrdData1****************
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_N")
      RowCount = Val(sData)
   
      ReDim pData(CONST_REPAIR_COL_COUNT - 1) As String
   
      For i = 0 To RowCount - 1
         pData(CONST_REPAIR_NUMBER) = i + 1
         pData(CONST_REPAIR_DESC) = gSASc.SASDGetValue(rcode, "N_REPAIR_DESC" & "[" & i & "]")
         pData(CONST_REPAIR_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(rcode, "N_EQ_SYSTEM_CODE" & "[" & i & "]")
         pData(CONST_REPAIR_SERVICE_CODE) = gSASc.SASDGetValue(rcode, "N_SERVICE_CODE" & "[" & i & "]")
         pData(CONST_REPAIR_EQ_SYSTEM_ID) = gSASc.SASDGetValue(rcode, "N_EQ_SYSTEM_ID" & "[" & i & "]")
         pData(CONST_REPAIR_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(rcode, "N_EQ_SYSTEM_NAME" & "[" & i & "]")
         mCArray1.Add pData
      Next i
   
      mCGridEx1.Rebind
   
      '***************GrdData2****************
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_P")
      RowCount = Val(sData)
   
      ReDim pData(CONST_PART_COL_COUNT - 1) As String
   
      For i = 0 To RowCount - 1
         pData(CONST_PART_REQ_DOC_NO) = gSASc.SASDGetValue(rcode, "P_PART_REQ_DOC_NO" & "[" & i & "]")
         pData(CONST_PART_MAKE_CODE) = gSASc.SASDGetValue(rcode, "P_MAKE_CODE" & "[" & i & "]")
         pData(CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "P_PART_CODE" & "[" & i & "]")
         pData(CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "P_PART_NAME" & "[" & i & "]")
         pData(CONST_PART_TYPE_CODE) = gSASc.SASDGetValue(rcode, "P_PART_TYPE_CODE" & "[" & i & "]")
         pData(CONST_PART_SEND_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "P_SEND_QUANTITY" & "[" & i & "]"), 0)
         pData(CONST_PART_UNIT_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "P_UNIT_PRICE" & "[" & i & "]"), 2, True)
         pData(CONST_PART_REQ_ID) = gSASc.SASDGetValue(rcode, "P_PART_REQ_ID" & "[" & i & "]")
         pData(CONST_PART_ID) = gSASc.SASDGetValue(rcode, "P_PART_ID" & "[" & i & "]")
         pData(CONST_PART_MAKE_NAME) = gSASc.SASDGetValue(rcode, "P_MAKE_NAME" & "[" & i & "]")
         pData(CONST_PART_TYPE_ID) = gSASc.SASDGetValue(rcode, "P_PART_TYPE_ID" & "[" & i & "]")
         pData(CONST_PART_TYPE_NAME) = gSASc.SASDGetValue(rcode, "P_PART_TYPE_NAME" & "[" & i & "]")
         pData(CONST_PART_PAY_ID) = gSASc.SASDGetValue(rcode, "P_PART_PAY_ID" & "[" & i & "]")
         mCArray2.Add pData
      Next i
   
      mCGridEx2.Rebind
   
      '***************GrdData3****************
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_Q")
      RowCount = Val(sData)
   
      ReDim pData(CONST_DESC_COL_COUNT - 1) As String
   
      For i = 0 To RowCount - 1
         temp = gSASc.SASDGetValue(rcode, "Q_FLAG_PART" & "[" & i & "]")
         Select Case temp
         Case CONST_PRIVATE_FLAG_PART
            pData(CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_PART_NAME
            pData(CONST_DESC_PART_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "Q_PART_QUANTITY" & "[" & i & "]"), 0, True)
         Case CONST_PRIVATE_FLAG_REPAIR
            pData(CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_REPAIR_NAME
            pData(CONST_DESC_PART_QUANTITY) = ""
         End Select
         temp = gSASc.SASDGetValue(rcode, "Q_FINISH_DATE" & "[" & i & "]")
         If Len(temp) > 0 Then
            pData(CONST_DESC_FINISH_DATE) = UserDateToThai(temp)
         Else
            pData(CONST_DESC_FINISH_DATE) = ""
         End If
         pData(CONST_DESC_PART_ORDER) = gSASc.SASDGetValue(rcode, "Q_PART_ORDER" & "[" & i & "]")
         pData(CONST_DESC_PART_NO) = gSASc.SASDGetValue(rcode, "Q_PART_NO" & "[" & i & "]")
         pData(CONST_DESC_PART_CODE) = gSASc.SASDGetValue(rcode, "Q_PART_CODE" & "[" & i & "]")
         pData(CONST_DESC_SERVICE_PRIVATE_DESC) = gSASc.SASDGetValue(rcode, "Q_SERVICE_PRIVATE_DESC" & "[" & i & "]")
         pData(CONST_DESC_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "Q_PRICE" & "[" & i & "]"), 2, True)
         
         pData(CONST_DESC_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, rcode, "Q_EQ_SYSTEM_ID", i)
         pData(CONST_DESC_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, rcode, "Q_EQ_SYSTEM_CODE", i)
         pData(CONST_DESC_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, rcode, "Q_EQ_SYSTEM_NAME", i)
         mCArray3.Add pData
      Next i
   
      mCGridEx3.Rebind
   
   End If
   
   GetMainData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMainData")
   err.Raise gErrhandler.LastErrNo, "GetMainData", gErrhandler.LastErrMsg
End Function

Private Function ListServicePrivateRec() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim pData() As String
   
   Dim lngRowCount As Long
   Dim i As Integer
   
   ListServicePrivateRec = False
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_PRIVATE_ID", mSERVICE_PRIVATE_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_LstServicePrivateRec", lngSin, lngSout) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = Val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))

   ReDim pData(CONST_DESC_COL_COUNT - 1) As String
   
   mCArray3.Clear
   For i = 0 To lngRowCount - 1
      pData(CONST_DESC_FLAG_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "Q_FLAG_PART", i)
      Select Case pData(CONST_DESC_FLAG_PART_CODE)
      Case CONST_PRIVATE_FLAG_PART
         pData(CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_PART_NAME
         pData(CONST_DESC_PART_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "Q_PART_QUANTITY", i))
      Case CONST_PRIVATE_FLAG_REPAIR
         pData(CONST_DESC_FLAG_PART) = CONST_PRIVATE_FLAG_REPAIR_NAME
         pData(CONST_DESC_PART_QUANTITY) = ""
      End Select
      
      pData(CONST_DESC_FINISH_DATE) = ThaiDate(SASDGetValue_Array(gSASc, lngSout, "Q_FINISH_DATE", i))
      pData(CONST_DESC_PART_ORDER) = (i + 1) 'SASDGetValue_Array(gSASc, lngSout, "Q_PART_ORDER", i)
      pData(CONST_DESC_PART_NO) = SASDGetValue_Array(gSASc, lngSout, "Q_PART_NO", i)
      pData(CONST_DESC_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "Q_PART_CODE", i)
      pData(CONST_DESC_SERVICE_PRIVATE_DESC) = SASDGetValue_Array(gSASc, lngSout, "Q_SERVICE_PRIVATE_DESC", i)
      pData(CONST_DESC_PRICE) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "Q_PRICE", i))
      pData(CONST_DESC_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "Q_EQ_SYSTEM_ID", i)
      pData(CONST_DESC_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "Q_EQ_SYSTEM_CODE", i)
      pData(CONST_DESC_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "Q_EQ_SYSTEM_NAME", i)
      
      mCArray3.Add pData
   Next i

   mCGridEx3.Rebind
   
   ListServicePrivateRec = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListServicePrivateRec")
   err.Raise gErrhandler.LastErrNo, "ListServicePrivateRec", gErrhandler.LastErrMsg
End Function

Private Sub AddService_code()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To 9
      cboService_code.AddItem (mSP_ID & i)
      cboService_code.ItemData(cboService_code.NewIndex) = mSP_ID & i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddService_code")
   err.Raise gErrhandler.LastErrNo, "AddService_code", gErrhandler.LastErrMsg
End Sub

Private Sub SumPrice()
On Error GoTo ErrHandle
Dim i As Long
Dim total As Double
   
   For i = 1 To mCArray3.ItemCount
      total = total + Format_Number(mCArray3.data(grdData3.RowIndex(i), CONST_DESC_PRICE), 2, False)
   Next i
   
   txtTotal.Text = Format_Number(total, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumPrice")
   err.Raise gErrhandler.LastErrNo, "SumPrice", gErrhandler.LastErrMsg
End Sub

Private Function InsertPage1() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngSout As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sServiceCode As String
Dim sPart_pay_id As String
Dim sSend_quantity As String
Dim i As Long
Dim RowCount As Long

   InsertPage1 = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskStartDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtEA2.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If optLubricate.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_PRIVATE_FLAG_JOB_LUBRICATE) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_TABLE_ID", mSERVICE_TABLE_ID) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_PRIVATE_FLAG_JOB_REPAIR) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If mskStartDate.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", DateDMY2YMD(Trim$(mskStartDate.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "P126_NO_IN", Trim$(txtP126_NO_IN.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "P126_NO_OUT", Trim$(txtP126_NO_OUT.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", IIf(chkApprove.value, "Y", "N")) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NAME", Trim$(cboReportName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPORT_POSITION", Trim$(txtReportPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskReporterDate.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(mskReporterDate.Text)) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", Trim$(txtApprovePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If chkApprove.value Then
      If mskApproverDate.Text <> gConstMskDate Then
         If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(mskApproverDate.Text)) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_NAME", Trim$(cboRepairBossName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboCloseName_Y.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   '***** รายการที่ตรวจซ่อม ******
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))) <> 0 Then

         sEq_system_id = Trim$(mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_ID))
         sDesc = Trim$(mCArray1.data(i, CONST_REPAIR_DESC))
         sServiceCode = Trim$(mCArray1.data(i, CONST_REPAIR_SERVICE_CODE))
         If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", i, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "REPAIR_DESC", sDesc, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_CODE", sServiceCode, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   '***** รายละเอียดรายการเบิกอะไหล่ ******
   RowCount = 0
   For i = 1 To mCArray2.ItemCount
     If Len(Trim$(mCArray2.data(i, CONST_PART_PAY_ID))) <> 0 Then

         sPart_pay_id = Trim$(mCArray2.data(i, CONST_PART_PAY_ID))
         sSend_quantity = Trim$(mCArray2.data(i, CONST_PART_SEND_QUANTITY))
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_PAY_ID", sPart_pay_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SEND_QUANTITY", sSend_quantity, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_P", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_InsServicePrivate", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   mDOC_NO = Trim$(txtEA2.Text)
   
   InsertPage1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPage1")
   err.Raise gErrhandler.LastErrNo, "InsertPage1", gErrhandler.LastErrMsg
End Function

Private Function Updatepage1() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim rcode As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sServiceCode As String
Dim sPart_pay_id As String
Dim sSend_quantity As String
Dim i As Long
Dim RowCount As Long

   Updatepage1 = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_ID", mSERVICE_PRIVATE_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskStartDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtEA2.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If optLubricate.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_PRIVATE_FLAG_JOB_LUBRICATE) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_TABLE_ID", mSERVICE_TABLE_ID) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_PRIVATE_FLAG_JOB_REPAIR) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If mskStartDate.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", DateDMY2YMD(Trim$(mskStartDate.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "P126_NO_IN", Trim$(txtP126_NO_IN.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "P126_NO_OUT", Trim$(txtP126_NO_OUT.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
    If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", IIf(chkApprove.value, "Y", "N")) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NAME", Trim$(cboReportName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPORT_POSITION", Trim$(txtReportPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskReporterDate.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(mskReporterDate.Text)) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", Trim$(txtApprovePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If chkApprove.value Then
      If mskApproverDate.Text <> gConstMskDate Then
         If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(mskApproverDate.Text)) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", IIf(chkApprove.value, "A", "O")) Then
      GoTo BEFORE_EXIT:
   End If
   
   '***** รายการที่ตรวจซ่อม ******
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))) <> 0 Then

         sEq_system_id = Trim$(mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_ID))
         sDesc = Trim$(mCArray1.data(i, CONST_REPAIR_DESC))
         sServiceCode = Trim$(mCArray1.data(i, CONST_REPAIR_SERVICE_CODE))
         If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", i, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "REPAIR_DESC", sDesc, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_CODE", sServiceCode, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   '***** รายละเอียดรายการเบิกอะไหล่ ******
   RowCount = 0
   For i = 1 To mCArray2.ItemCount
     If Len(Trim$(mCArray2.data(i, CONST_PART_PAY_ID))) <> 0 Then

         sPart_pay_id = Trim$(mCArray2.data(i, CONST_PART_PAY_ID))
         sSend_quantity = Trim$(mCArray2.data(i, CONST_PART_SEND_QUANTITY))
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_PAY_ID", sPart_pay_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SEND_QUANTITY", sSend_quantity, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_P", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_UpdServicePrivate1", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   mDOC_NO = Trim$(txtEA2.Text)
   
   Updatepage1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Updatepage1")
   err.Raise gErrhandler.LastErrNo, "Updatepage1", gErrhandler.LastErrMsg
End Function

Private Function Updatepage2() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim rcode As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sServiceCode As String
Dim sPart_pay_id As String
Dim sSend_quantity As String
Dim i As Long
Dim RowCount As Long

   Updatepage2 = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_ID", mSERVICE_PRIVATE_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskStartDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "COMPANY_NAME", Trim$(txtCompany_name.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "COMPANY_ADDR", Trim$(txtCompany_Addr.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "COMPANY_TEL", Trim$(txtCompany_Tel.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "COMPANY_MGR", Trim$(txtCompany_Mgr.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_NAME", Trim$(cboRepairBossName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskRepair_Boss_Date.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_DATE", DateDMY2YMD(Trim$(mskRepair_Boss_Date.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Len(Trim$(txtElse.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "OTHER_PRICE", Format_Number(Trim$(txtElse.Text), 2, False)) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "OTHER_PRICE", 0) Then
         GoTo BEFORE_EXIT:
      End If
   End If
         
   If chkClose_Job.value = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CLOSE_JOB", "Y") Then
         GoTo BEFORE_EXIT:
      End If
      If optRepair_Y.value = True Then
         If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "N") Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "OBSTACLE", "") Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboCloseName_Y.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If mskClose_Date_Y.Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", DateDMY2YMD(Trim$(mskClose_Date_Y.Text))) Then
               GoTo BEFORE_EXIT:
            End If
         Else
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", "") Then
               GoTo BEFORE_EXIT:
            End If
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "Y") Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "OBSTACLE", Trim$(txtObstacle.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboCloseName_N.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If mskClose_Date_N.Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", DateDMY2YMD(Trim$(mskClose_Date_N.Text))) Then
               GoTo BEFORE_EXIT:
            End If
         Else
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", "") Then
               GoTo BEFORE_EXIT:
            End If
         End If
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CLOSE_JOB", "N") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "N") Then
         GoTo BEFORE_EXIT:
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", cboCloseName_Y.Text) Then
         GoTo BEFORE_EXIT:
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "OBSTACLE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   '***** รายการที่ตรวจซ่อม ******
   RowCount = 0
   For i = 1 To mCArray3.ItemCount
     If Len(Trim$(mCArray3.data(i, CONST_DESC_FLAG_PART))) <> 0 Then

         Select Case Trim$(mCArray3.data(i, CONST_DESC_FLAG_PART))
         Case CONST_PRIVATE_FLAG_PART_NAME
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER", Trim$(mCArray3.data(i, CONST_DESC_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_PART", CONST_PRIVATE_FLAG_PART, RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_DESC", Trim$(mCArray3.data(i, CONST_DESC_SERVICE_PRIVATE_DESC)), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_NO", Trim$(mCArray3.data(i, CONST_DESC_PART_NO)), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_QUANTITY", Format_Number(Trim$(mCArray3.data(i, CONST_DESC_PART_QUANTITY)), 0, False), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_CODE", Trim$(mCArray3.data(i, CONST_DESC_PART_CODE)), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", Format_Number(Trim$(mCArray3.data(i, CONST_DESC_PRICE)), 2, False), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", Trim$(mCArray3.data(i, CONST_DESC_EQ_SYSTEM_ID)), RowCount) Then GoTo BEFORE_EXIT
         Case CONST_PRIVATE_FLAG_REPAIR_NAME
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER", Trim$(mCArray3.data(i, CONST_DESC_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_PART", CONST_PRIVATE_FLAG_REPAIR, RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_DESC", Trim$(mCArray3.data(i, CONST_DESC_SERVICE_PRIVATE_DESC)), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_QUANTITY", 1, RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", Format_Number(Trim$(mCArray3.data(i, CONST_DESC_PRICE)), 2, False), RowCount) Then GoTo BEFORE_EXIT
            If mCArray3.data(i, CONST_DESC_FINISH_DATE) <> "" Then
               If Not SASDAddVar_Array(gSASc, pSASD, "FINISH_DATE", DateDMY2YMD(Trim$(mCArray3.data(i, CONST_DESC_FINISH_DATE))), RowCount) Then
                  GoTo BEFORE_EXIT:
               End If
            Else
               If Not SASDAddVar_Array(gSASc, pSASD, "FINISH_DATE", "", RowCount) Then
                  GoTo BEFORE_EXIT:
               End If
            End If
            If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", Trim$(mCArray3.data(i, CONST_DESC_EQ_SYSTEM_ID)), RowCount) Then GoTo BEFORE_EXIT
         End Select
         RowCount = RowCount + 1

     End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_UpdServicePrivate2", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   Updatepage2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Updatepage2")
   err.Raise gErrhandler.LastErrNo, "Updatepage2", gErrhandler.LastErrMsg
End Function

Private Sub ClearStoreData()
On Error GoTo ErrHandle

   mSERVICE_PRIVATE_ID = ""
   mEq_system_id = ""
   mSERVICE_TABLE_ID = ""
   mREPAIR_REQ_ID = ""
   mREPAIR_ORDER_ID = ""
   mDOH_ID = ""
   mSP_ID = ""
   mSP_DESC = ""
   mEQ_MAKE_CODE = ""
   mEQ_MODEL_CODE = ""
   mOrg_ID = ""
   mORG_CODE_SCODE = ""
   mOrg_Name = ""
   mP405StartDate = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearStoreData")
   err.Raise gErrhandler.LastErrNo, "ClearStoreData", gErrhandler.LastErrMsg
End Sub

Private Function MySearchP405() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim cls As clsPipeData

   MySearchP405 = False
   
   strServiceName = "E4_SrhRepairOrder"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO", Trim$(txtP601.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO", Trim$(txtP405.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = Val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = Val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   If lngRowCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If
   
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(0, "REPAIR_ORDER_DOC_STATUS")
      Call .SetValue(1, "REPAIR_REQ_DOC_NO")
      Call .SetValue(2, "REPAIR_ORDER_DOC_NO")
      Call .SetValue(3, "DOH_NO")
      Call .SetValue(4, "REPAIR_REQ_ID")
      Call .SetValue(5, "REPAIR_ORDER_ID")
      Call .SetValue(6, "EQ_MAKE_NAME")
      Call .SetValue(7, "EQ_MODEL_NAME")
      Call .SetValue(8, "SP_ID")
      Call .SetValue(9, "REPAIR_ORDER_START_DATE")

      For i = 1 To lngRowCount
   
         lngRow = i - 1
         If .GetValue(0) <> gReqStatus.Close Then
            txtP601.Text = .GetValue(1)
            txtP405.Text = .GetValue(2)
            txtMachineNo.Text = Format_Machine(.GetValue(3))
            mREPAIR_REQ_ID = .GetValue(4)
            mREPAIR_ORDER_ID = .GetValue(5)
            txtMakeName.Text = .GetValue(6)
            txtModelName.Text = .GetValue(7)
            mSP_ID = .GetValue(8)
            mP405StartDate = .GetValue(9)
            mP405StartDate = SmartIIf(Len(mP405StartDate) = 0, "", ThaiDate(mP405StartDate))
         Else
            MsgBox GetMsg(Load_Data_Fail, "ใบสั่งงานปิดแล้ว ไม่สามารถนำมาอ้างได้"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT:
         End If
      Next i
   
   End With

   MySearchP405 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchP405")
   err.Raise gErrhandler.LastErrNo, "MySearchP405", gErrhandler.LastErrMsg
End Function

Private Sub txtElse_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtElse, 2, False)
   Call SetHighLightTextBox(txtElse)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtElse_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtElse_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtElse.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtElse_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtElse_LostFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtElse, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtElse_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_system_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEq_system_name.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_system_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_system_id_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEq_system_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_system_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_system_id_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim code As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtEq_system_id.Text)) = 0 Then
      GoTo BEFORE_EXIT:
   End If

   code = Trim$(txtEq_system_id.Text)
   If Not GetEq_System(code) Then
      GoTo BEFORE_EXIT:
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtEq_system_id.Enabled Then
      txtEq_system_id.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_system_id_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetEq_System(mEq_System_Code As String, Optional ByVal Index As Integer = -1) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetEq_System = False
   
   strServiceName = "E4_GetEquipSystem"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Index = -1 Then
      If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtEq_system_id.Text)) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", txtEqSystemCode(Index).Text) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Index = -1 Then
      mEq_system_id = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID")
      txtEq_system_name.Text = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_NAME")
   Else
      If SASDGetValue(gSASc, lngSout, "EQ_SYSTEM_LEVEL") = "2" Then
         MsgBox GetMsg(No_Data_Match, "รหัสระบบ", "ต้องเป็นรหัสระบบหลัก"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT:
      End If

      txtEqSystemCode(Index).tag = SASDGetValue(gSASc, lngSout, "EQ_SYSTEM_ID")
      txtEqSystemName(Index).Text = SASDGetValue(gSASc, lngSout, "EQ_SYSTEM_NAME")
   End If

   GetEq_System = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEq_System")
   err.Raise gErrhandler.LastErrNo, "GetEq_System", gErrhandler.LastErrMsg
End Function

Private Sub txtEqSystemCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtEqSystemCode(Index).tag = ""
   txtEqSystemName(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqSystemCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqSystemCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim code As String

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtEqSystemCode(Index).Text)) = 0 Then
      GoTo BEFORE_EXIT:
   End If

   code = Trim$(txtEqSystemCode(Index).Text)
   If Not GetEq_System(code, Index) Then
      GoTo BEFORE_EXIT:
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqSystemCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJob_Service_Private_Desc_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtJob_Service_Private_Desc)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJob_Service_Private_Desc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJobOrder_Click()
   Call SetHighLightTextBox(txtJobOrder)
End Sub

Private Sub txtJobPrice_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtJobPrice, 2, False)
   Call SetHighLightTextBox(txtJobPrice)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJobPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJobPrice_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   KeyAscii = FloatKey(KeyAscii, txtJobPrice.Text)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtJobPrice_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJobPrice_LostFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtJobPrice, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJobPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtObstacle_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtObstacle)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtObstacle_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_NO_IN_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP126_NO_IN)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_NO_IN_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtP126_NO_OUT_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP126_NO_OUT)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_NO_OUT_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      txtMachineNo.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      txtMachineNo.Text = gConstMachineFormat8
   End If
   cboService_code.Clear
   txtMakeName.Text = ""
   txtModelName.Text = ""
   txtP601.Text = ""
   mREPAIR_ORDER_ID = ""
   mP405StartDate = ""
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP405)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim temp As String

   If KeyCode = vbKeyReturn Then
      cboService_code.Clear
      If Len(Trim$(txtP405.Text)) > 0 Then
         If Not MySearchP405 Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               txtMachineNo.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               txtMachineNo.Text = gConstMachineFormat8
            End If
            cboService_code.Clear
            txtMakeName.Text = ""
            txtModelName.Text = ""
            txtP601.Text = ""
            mREPAIR_ORDER_ID = ""
            txtP405.Text = ""
            GoTo BEFORE_EXIT:
         End If
         Call AddService_code
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP601_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim temp As String
   
   mREPAIR_REQ_ID = ""
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP601_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim temp As String

   If KeyCode = vbKeyReturn Then
      cboService_code.Clear
      If Len(Trim$(txtP601.Text)) > 0 Then
         temp = Trim$(txtP601.Text)
         If Not GetDataP601(temp) Then
            GoTo BEFORE_EXIT:
         End If
         Call AddService_code
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetDataP601(DOC_NO As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strLike As String
   
   Dim i As Long
   Dim varCount As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pRepairReqID As String
   Dim pSpID As String
   Dim pDocNo As String
   Dim pDohno As String
   Dim pEqmakename As String
   Dim pEqmodelname As String
   
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   GetDataP601 = False
   
   strServiceName = "E4_SrhRepairReq"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", DOC_NO) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", gReqStatus.Open) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = Val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = Val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   varCount = 6  'จำนวนตัวแปรที่จะเรียกจาก service
   ReDim aStart(varCount) As Long
   ReDim aString(varCount) As String
   ReDim aEof(varCount) As Boolean
   
   For i = 0 To varCount - 1
      aStart(i) = 1
   Next i
   
   aString(0) = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_ID")
   aString(1) = SASDGetValue(gSASc, lngSout, "SP_ID")
   aString(2) = SASDGetValue(gSASc, lngSout, "DOC_NO")
   aString(3) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(4) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   aString(5) = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   
   pRepairReqID = GetParam(aString(0), aStart(0), aEof(0))
   pSpID = GetParam(aString(1), aStart(1), aEof(1))
   pDocNo = GetParam(aString(2), aStart(2), aEof(2))
   pDohno = GetParam(aString(3), aStart(3), aEof(3))
   pEqmakename = GetParam(aString(4), aStart(4), aEof(4))
   pEqmodelname = GetParam(aString(5), aStart(5), aEof(5))
   
   mREPAIR_REQ_ID = pRepairReqID
   mSP_ID = pSpID
   txtP601.Text = pDocNo
   txtMachineNo.Text = Format_Machine(pDohno)
   txtMakeName.Text = pEqmakename
   txtModelName.Text = pEqmodelname
   
   GetDataP601 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataP601")
   err.Raise gErrhandler.LastErrNo, "GetDataP601", gErrhandler.LastErrMsg
End Function

Private Sub txtP608_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      txtMachineNo.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      txtMachineNo.Text = gConstMachineFormat8
   End If
   cboService_code.Clear
   mSERVICE_TABLE_ID = ""
   txtMakeName.Text = ""
   txtModelName.Text = ""
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP608_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP608_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim temp As String

'   If KeyCode = vbKeyReturn Then
'      If Len(Trim$(txtP608.Text)) > 0 Then
'         If Not MySearchP608 Then
'            GoTo BEFORE_EXIT:
'         End If
'      End If
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPart_Code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_No_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPart_No)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_Service_Private_Desc_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPart_Service_Private_Desc)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Service_Private_Desc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_Total_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtPart_Total, 0, False)
   Call SetHighLightTextBox(txtPart_Total)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Total_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_Total_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtPart_Total.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Total_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_Total_LostFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtPart_Total, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Total_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartOrder_Click()
   Call SetHighLightTextBox(txtPartOrder)
End Sub

Private Sub txtPartPrice_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtPartPrice, 2, False)
   Call SetHighLightTextBox(txtPartPrice)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartPrice_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   KeyAscii = FloatKey(KeyAscii, txtPartPrice.Text)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartPrice_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartPrice_LostFocus()
On Error GoTo ErrHandle

  Call SetReplaceFormatNumberTextBox(txtPartPrice, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearForm()
On Error GoTo ErrHandle
Dim UI As control

   For Each UI In Controls
      If TypeOf UI Is SmartTextBox Then
         If UI.name <> txtEA2.name Then
            UI.Text = ""
         End If
      ElseIf TypeOf UI Is MaskEdBox Then
         If UI.name = txtMachineNo.name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               txtMachineNo.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               txtMachineNo.Text = gConstMachineFormat8
            End If
         Else
            UI.Text = gConstMskDate
         End If
      ElseIf TypeOf UI Is ComboBox Then
         UI.listindex = -1
      ElseIf TypeOf UI Is CheckBox Then
         UI.value = 0
      ElseIf TypeOf UI Is ComboSelect Then
         UI.Text = ""
         UI.listindex = -1
      End If
   Next
   mCArray1.Clear
   mCGridEx1.DataClear
   mCGridEx1.Rebind

   mCArray2.Clear
   mCGridEx2.DataClear
   mCGridEx2.Rebind

   mCArray3.Clear
   mCGridEx3.DataClear
   mCGridEx3.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearForm")
   err.Raise gErrhandler.LastErrNo, "ClearForm", gErrhandler.LastErrMsg
End Sub

Private Sub txtRepair_desc_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRepair_Desc)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRepair_Desc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReportName_Change()
   txtReportPosition.Text = cboReportName.Text2
End Sub

Private Sub cboReportName_Click()
   txtReportPosition.Text = cboReportName.Text2
End Sub

Private Sub cboApproveName_Change()
   txtApprovePosition.Text = cboApproveName.Text2
End Sub

Private Sub cboApproveName_Click()
   txtApprovePosition.Text = cboApproveName.Text2
End Sub

Private Sub SelectEqSystem(ByVal Index As Integer)
On Error GoTo ErrHandle
   
   Dim strID As String
   Dim strCode As String
   Dim strName As String
   Dim frm As frmEMSS411s
   
   Set frm = New frmEMSS411s
   
   frm.EQ_SYSTEM_LEVEL = "1"
   frm.show vbModal
   
   strID = frm.EQ_ID
   strCode = frm.EQ_Code
   strName = frm.EQ_Name
   
   If Len(strID) = 0 Or Len(strCode) = 0 Or Len(strName) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtEqSystemCode(Index).tag = strID
   txtEqSystemCode(Index).Text = strCode
   txtEqSystemName(Index).Text = strName
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectEqSystem")
   err.Raise gErrhandler.LastErrNo, "SelectEqSystem", gErrhandler.LastErrMsg
End Sub
