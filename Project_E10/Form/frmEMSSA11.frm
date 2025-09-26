VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA11 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   7500
   ClientLeft      =   465
   ClientTop       =   1020
   ClientWidth     =   12240
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7500
   ScaleWidth      =   12240
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   15
      TabIndex        =   0
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   1
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2670
      TabIndex        =   2
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9090
      TabIndex        =   5
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4005
      TabIndex        =   3
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5325
      TabIndex        =   4
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10415
      TabIndex        =   7
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10415
      TabIndex        =   6
      Top             =   6660
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   15
      TabIndex        =   8
      Top             =   0
      Width           =   11700
      Begin VB.OptionButton optFlagRequest 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ซื้อเข้าคลังพัสดุ"
         Height          =   315
         Index           =   1
         Left            =   2745
         TabIndex        =   42
         Top             =   300
         Width           =   1365
      End
      Begin VB.OptionButton optFlagRequest 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ซื้อมาจ่ายไป"
         Height          =   315
         Index           =   0
         Left            =   1335
         TabIndex        =   41
         Top             =   300
         Width           =   1245
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   6045
         Style           =   1  'Graphical
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdF102No 
         Caption         =   "..."
         Height          =   315
         Left            =   3270
         TabIndex        =   39
         Top             =   660
         Width           =   375
      End
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   120
         TabIndex        =   9
         Top             =   6120
         Width           =   11400
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   510
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
            Left            =   3360
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
            Left            =   6330
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
            Left            =   9450
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5610
            TabIndex        =   17
            Top             =   60
            Width           =   675
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8490
            TabIndex        =   16
            Top             =   60
            Width           =   885
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2670
            TabIndex        =   15
            Top             =   60
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   30
            TabIndex        =   14
            Top             =   60
            Width           =   435
         End
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   150
         TabIndex        =   18
         Top             =   2280
         Width           =   7485
         _ExtentX        =   13203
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
      Begin EMS.SmartTextBox txtF102No 
         Height          =   315
         Left            =   1335
         TabIndex        =   43
         Top             =   660
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtSectionName 
         Height          =   315
         Left            =   1335
         TabIndex        =   44
         Top             =   1035
         Width           =   6180
         _ExtentX        =   10901
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtSectionFrom 
         Height          =   315
         Left            =   1335
         TabIndex        =   45
         Top             =   1410
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
         Left            =   1335
         TabIndex        =   46
         Top             =   1785
         Width           =   9045
         _ExtentX        =   15954
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtSectionTo 
         Height          =   315
         Left            =   5010
         TabIndex        =   47
         Top             =   1410
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
         Height          =   315
         Index           =   0
         Left            =   5010
         TabIndex        =   48
         Top             =   660
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3400
         Index           =   0
         Left            =   120
         TabIndex        =   19
         Top             =   2670
         Width           =   11460
         Begin VB.Frame fraDetail 
            BackColor       =   &H00E8EFE0&
            Height          =   1425
            Left            =   120
            TabIndex        =   20
            Top             =   1890
            Width           =   11200
            Begin VB.CommandButton cmdCancelItem 
               Caption         =   "ยกเลิกรายการ"
               Height          =   315
               Left            =   9690
               TabIndex        =   32
               Top             =   990
               Width           =   1300
            End
            Begin VB.CommandButton cmdSaveItem 
               Caption         =   "บันทึกรายการ"
               Height          =   315
               Left            =   9690
               TabIndex        =   31
               Top             =   615
               Width           =   1300
            End
            Begin VB.CommandButton cmdOfficeMat 
               Caption         =   "..."
               Height          =   315
               Left            =   2850
               TabIndex        =   24
               TabStop         =   0   'False
               Top             =   615
               Width           =   375
            End
            Begin VB.CommandButton cmdDeleteItem 
               Caption         =   "ลบรายการ"
               Height          =   315
               Left            =   9690
               TabIndex        =   23
               Top             =   990
               Width           =   1300
            End
            Begin VB.CommandButton cmdEditItem 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   9690
               TabIndex        =   22
               Top             =   615
               Width           =   1300
            End
            Begin VB.CommandButton cmdAddItem 
               Caption         =   "เพิ่มรายการ"
               Height          =   315
               Left            =   9690
               TabIndex        =   21
               Top             =   240
               Width           =   1300
            End
            Begin EMS.SmartTextBox txtQuantity 
               Height          =   315
               Left            =   7460
               TabIndex        =   25
               Top             =   990
               Width           =   795
               _ExtentX        =   1402
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtOrderNo 
               Height          =   315
               Left            =   1320
               TabIndex        =   26
               Top             =   240
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               Alignment       =   2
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
            Begin EMS.SmartTextBox txtOfficeMatCode 
               Height          =   315
               Left            =   1320
               TabIndex        =   27
               Top             =   615
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtOfficeMatName 
               Height          =   315
               Left            =   3255
               TabIndex        =   28
               TabStop         =   0   'False
               Top             =   615
               Width           =   5000
               _ExtentX        =   8811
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
            Begin EMS.SmartTextBox txtOfficeMatTypeCode 
               Height          =   315
               Left            =   3255
               TabIndex        =   29
               TabStop         =   0   'False
               Top             =   240
               Width           =   400
               _ExtentX        =   714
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
            Begin EMS.SmartTextBox txtOfficeMatTypeName 
               Height          =   315
               Left            =   3685
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   240
               Width           =   4570
               _ExtentX        =   8070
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
            Begin EMS.SmartTextBox txtMatMakeName 
               Height          =   315
               Left            =   2130
               TabIndex        =   98
               TabStop         =   0   'False
               Top             =   990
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
            Begin EMS.SmartTextBox txtMatMakeCode 
               Height          =   315
               Left            =   1320
               TabIndex        =   99
               TabStop         =   0   'False
               Top             =   990
               Width           =   780
               _ExtentX        =   1376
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
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "ยี่ห้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   930
               TabIndex        =   100
               Top             =   990
               Width           =   300
            End
            Begin VB.Label lblOfficeMatType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2310
               TabIndex        =   36
               Top             =   240
               Width           =   870
            End
            Begin VB.Label lblOfficeMat 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   270
               TabIndex        =   35
               Top             =   600
               Width           =   960
            End
            Begin VB.Label lblOrderNo 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลำดับที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   780
               TabIndex        =   34
               Top             =   240
               Width           =   480
            End
            Begin VB.Label lblQuantity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่ขอเบิก"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   6315
               TabIndex        =   33
               Top             =   990
               Width           =   1065
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1635
            Left            =   120
            TabIndex        =   37
            Top             =   240
            Width           =   11200
            _ExtentX        =   19764
            _ExtentY        =   2884
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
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
            FormatStyle(1)  =   "frmEMSSA11.frx":0000
            FormatStyle(2)  =   "frmEMSSA11.frx":015C
            FormatStyle(3)  =   "frmEMSSA11.frx":020C
            FormatStyle(4)  =   "frmEMSSA11.frx":02C0
            FormatStyle(5)  =   "frmEMSSA11.frx":0398
            FormatStyle(6)  =   "frmEMSSA11.frx":0450
            FormatStyle(7)  =   "frmEMSSA11.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA11.frx":0550
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3400
         Index           =   2
         Left            =   120
         TabIndex        =   96
         Top             =   2670
         Width           =   11460
         Begin VB.CommandButton cmdEditCancel 
            Caption         =   "แก้ไข"
            Height          =   375
            Left            =   10010
            TabIndex        =   105
            Top             =   2475
            Width           =   1300
         End
         Begin VB.CommandButton cmdCancelClose 
            Caption         =   "ยกเลิก"
            Height          =   375
            Left            =   10010
            TabIndex        =   106
            Top             =   2910
            Width           =   1300
         End
         Begin VB.CommandButton cmdSaveClose 
            Caption         =   "บันทึก"
            Height          =   375
            Left            =   10010
            TabIndex        =   107
            Top             =   2475
            Width           =   1300
         End
         Begin EMS.SmartTextBox txtCancelRemark 
            Height          =   660
            Left            =   5190
            TabIndex        =   104
            Top             =   2505
            Width           =   4695
            _ExtentX        =   8334
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CheckBox chkCancelClose 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ยกเลิกใบเบิก เนื่องจากไม่ต้องการจัดซื้อ"
            Height          =   285
            Left            =   120
            TabIndex        =   102
            Top             =   2790
            Width           =   3615
         End
         Begin VB.CheckBox chkCancel 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ปิดใบเบิก เนื่องจากไม่ต้องการวัสดุสำนักงานค้างจ่าย"
            Height          =   285
            Left            =   120
            TabIndex        =   101
            Top             =   2460
            Width           =   4035
         End
         Begin GridEX20.GridEX grdDataPay 
            Height          =   2145
            Left            =   120
            TabIndex        =   97
            Top             =   210
            Width           =   11190
            _ExtentX        =   19738
            _ExtentY        =   3784
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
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
            FormatStyle(1)  =   "frmEMSSA11.frx":0728
            FormatStyle(2)  =   "frmEMSSA11.frx":0884
            FormatStyle(3)  =   "frmEMSSA11.frx":0934
            FormatStyle(4)  =   "frmEMSSA11.frx":09E8
            FormatStyle(5)  =   "frmEMSSA11.frx":0AC0
            FormatStyle(6)  =   "frmEMSSA11.frx":0B78
            FormatStyle(7)  =   "frmEMSSA11.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA11.frx":0C78
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   4260
            TabIndex        =   103
            Top             =   2485
            Width           =   825
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3405
         Index           =   1
         Left            =   120
         TabIndex        =   55
         Top             =   2670
         Width           =   11460
         Begin VB.Frame fraRequest 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้เบิก"
            Height          =   1395
            Left            =   150
            TabIndex        =   89
            Top             =   180
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   1
               Left            =   1975
               Style           =   1  'Graphical
               TabIndex        =   90
               TabStop         =   0   'False
               Top             =   990
               Width           =   375
            End
            Begin EMS.SmartTextBox txtRequestPos 
               Height          =   315
               Left            =   945
               TabIndex        =   91
               Top             =   615
               Width           =   2265
               _ExtentX        =   3995
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
               Height          =   315
               Index           =   1
               Left            =   945
               TabIndex        =   92
               Top             =   990
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboRequestName 
               Height          =   315
               Left            =   240
               TabIndex        =   93
               Top             =   240
               Width           =   3000
               _ExtentX        =   5292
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
            Begin VB.Label lblRequestPos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   240
               TabIndex        =   95
               Top             =   615
               Width           =   600
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Index           =   1
               Left            =   540
               TabIndex        =   94
               Top             =   990
               Width           =   315
            End
         End
         Begin VB.Frame fraAppr 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้อนุมัติให้เบิก"
            Height          =   1395
            Left            =   180
            TabIndex        =   82
            Top             =   1890
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   2
               Left            =   1975
               Style           =   1  'Graphical
               TabIndex        =   83
               TabStop         =   0   'False
               Top             =   990
               Width           =   375
            End
            Begin EMS.SmartTextBox txtApprPos 
               Height          =   315
               Left            =   945
               TabIndex        =   84
               Top             =   615
               Width           =   2265
               _ExtentX        =   3995
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
               Height          =   315
               Index           =   2
               Left            =   945
               TabIndex        =   85
               Top             =   990
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboApprName 
               Height          =   315
               Left            =   240
               TabIndex        =   86
               Top             =   240
               Width           =   3000
               _ExtentX        =   5292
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
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Index           =   2
               Left            =   555
               TabIndex        =   88
               Top             =   990
               Width           =   315
            End
            Begin VB.Label lblApprPos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   270
               TabIndex        =   87
               Top             =   615
               Width           =   600
            End
         End
         Begin VB.CheckBox chkFlagApproval 
            BackColor       =   &H00E8EFE0&
            Caption         =   "อนุมัติให้เบิก"
            Height          =   255
            Left            =   1380
            TabIndex        =   81
            Top             =   1620
            Width           =   1215
         End
         Begin VB.Frame fraApprPay 
            BackColor       =   &H00E8EFE0&
            Caption         =   "จ่ายได้"
            Height          =   1395
            Left            =   3990
            TabIndex        =   75
            Top             =   180
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   3
               Left            =   2270
               Style           =   1  'Graphical
               TabIndex        =   76
               TabStop         =   0   'False
               Top             =   930
               Width           =   375
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   3
               Left            =   1245
               TabIndex        =   77
               Top             =   930
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboPayApprName 
               Height          =   315
               Left            =   240
               TabIndex        =   78
               Top             =   240
               Width           =   3000
               _ExtentX        =   5292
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
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Index           =   3
               Left            =   840
               TabIndex        =   80
               Top             =   930
               Width           =   315
            End
            Begin VB.Label lblApprPayName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หัวหน้าพัสดุ"
               Height          =   195
               Left            =   1335
               TabIndex        =   79
               Top             =   630
               Width           =   810
            End
         End
         Begin VB.Frame fraAccount 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ลงบัญชีพัสดุเมื่อ"
            Height          =   1215
            Left            =   7770
            TabIndex        =   70
            Top             =   180
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   5
               Left            =   1840
               Style           =   1  'Graphical
               TabIndex        =   71
               TabStop         =   0   'False
               Top             =   360
               Width           =   375
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   5
               Left            =   810
               TabIndex        =   72
               Top             =   360
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboAccountName 
               Height          =   315
               Left            =   810
               TabIndex        =   73
               Top             =   735
               Width           =   2610
               _ExtentX        =   4604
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
            Begin VB.Label lblAccountName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บัญชีพัสดุ"
               Height          =   195
               Left            =   105
               TabIndex        =   74
               Top             =   735
               Width           =   660
            End
         End
         Begin VB.Frame fraReceive 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รับของเมื่อ"
            Height          =   1785
            Left            =   7770
            TabIndex        =   61
            Top             =   1500
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   6
               Left            =   1840
               Style           =   1  'Graphical
               TabIndex        =   62
               TabStop         =   0   'False
               Top             =   240
               Width           =   375
            End
            Begin EMS.SmartTextBox txtReceiveDetail 
               Height          =   315
               Left            =   810
               TabIndex        =   63
               Top             =   615
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtReceivePos 
               Height          =   315
               Left            =   810
               TabIndex        =   64
               Top             =   1335
               Width           =   2570
               _ExtentX        =   4524
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
               Height          =   315
               Index           =   6
               Left            =   810
               TabIndex        =   65
               Top             =   240
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReceiveName 
               Height          =   315
               Left            =   810
               TabIndex        =   66
               Top             =   990
               Width           =   2610
               _ExtentX        =   4604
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
            Begin VB.Label lblReceiveName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้รับของ"
               Height          =   195
               Left            =   180
               TabIndex        =   69
               Top             =   990
               Width           =   555
            End
            Begin VB.Label lblReceiveDetail 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รายการ"
               Height          =   195
               Left            =   195
               TabIndex        =   68
               Top             =   615
               Width           =   540
            End
            Begin VB.Label lblReceivePos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   135
               TabIndex        =   67
               Top             =   1335
               Width           =   600
            End
         End
         Begin VB.Frame fraPay 
            BackColor       =   &H00E8EFE0&
            Caption         =   "จ่ายเมื่อ"
            Height          =   1395
            Left            =   3990
            TabIndex        =   56
            Top             =   1890
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   4
               Left            =   1810
               Style           =   1  'Graphical
               TabIndex        =   57
               TabStop         =   0   'False
               Top             =   360
               Width           =   375
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   4
               Left            =   780
               TabIndex        =   58
               Top             =   360
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboPayName 
               Height          =   315
               Left            =   780
               TabIndex        =   59
               Top             =   735
               Width           =   2610
               _ExtentX        =   4604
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
            Begin VB.Label lblPayName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "คลังพัสดุ"
               Height          =   195
               Left            =   120
               TabIndex        =   60
               Top             =   735
               Width           =   585
            End
         End
      End
      Begin VB.Label lblSectionTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4740
         TabIndex        =   54
         Top             =   1410
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบเบิก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   4125
         TabIndex        =   53
         Top             =   660
         Width           =   795
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   555
         TabIndex        =   52
         Top             =   1770
         Width           =   675
      End
      Begin VB.Label lblSectionFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "จาก"
         Height          =   195
         Left            =   960
         TabIndex        =   51
         Top             =   1410
         Width           =   270
      End
      Begin VB.Label lblSectionName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         Height          =   195
         Left            =   540
         TabIndex        =   50
         Top             =   1035
         Width           =   690
      End
      Begin VB.Label lblF102No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบเบิกเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   390
         TabIndex        =   49
         Top             =   660
         Width           =   840
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7770
         TabIndex        =   38
         Top             =   2310
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmEMSSA11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA11"
Private Const SCREEN_ID = "EMSSA11"
Private Const TITLE_NAME = " ใบเบิก-จ่ายพัสดุ (พ.1-02)"

Public Event UnloadForm()

Private Enum GCOL
   C_ORDER_NO
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_SHORT_NAME
   C_QUANTITY
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_MAKE_NAME
   C_COUNT
End Enum

Private Enum GCOL_P
   C_SEQUENCE
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_SHORT_NAME
   C_QUANTITY
   C_QUANTITY_STOCK
   C_QUANTITY_PURCHASE
   C_UNIT_PRICE
   C_TOTAL_PRICE
   C_PAY_DATE
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_COUNT
End Enum

Private Const CA_TAB_REQUEST As Integer = 0
Private Const CA_TAB_SIGN As Integer = 1
Private Const CA_TAB_PAY As Integer = 2
Private Const CA_F102_DATE As Integer = 0
Private Const CA_REQUEST_DATE As Integer = 1
Private Const CA_APPR_DATE As Integer = 2
Private Const CA_PAY_APPR_DATE As Integer = 3
Private Const CA_PAY_DATE As Integer = 4
Private Const CA_ACCOUNT_DATE As Integer = 5
Private Const CA_RECEIVE_DATE As Integer = 6
Private Const CA_FLAG_REQUEST_FOR_PAY As Integer = 0
Private Const CA_FLAG_REQUEST_FOR_STOCK As Integer = 1

Private Const TAB_REQUEST_NAME As String = "รายการเบิกพัสดุ"
Private Const TAB_SIGN_NAME As String = "ข้อมูลการลงนาม"
Private Const TAB_PAY_NAME As String = "รายการจ่ายพัสดุ"

Private Const SVO_C As String = "C" ' สำหรับหน้าจัดทำ พ.1-02
Private Const SVO_P As String = "P" 'สำหรับหน้าจ่าย

Private Const SORT_TYPE_FIRST As String = "F"
Private Const SORT_TYPE_MID As String = "M"
Private Const SORT_TYPE_LAST As String = "L"

Private Const FIELD_F102_NO As String = "F102_NO"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mCArrayPay As CgrdArray
Private mCGridExPay As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode

Private mClsOM As clsOfficeMat
Private mF102ID As String
Private mF102No As String
Private mSTATUS As String
Private mPurchaseDesc As String
Private mFlagPartialRec As String
Private mFlagApproval As String

Private Sub cmdCancelClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
         txtF102No.Text = mF102No
         Call ClearData(True)
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Call SetCloseMode
   
   mLock.UnlockUI
   If txtCancelRemark.Enabled And txtCancelRemark.Visible Then
      txtCancelRemark.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
     
   If Not CloseF102 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   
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
   
   Call InitialGrid
   Call InitialGridPay
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mCArrayPay = Nothing
   Set mCGridExPay = Nothing
   Set mClsOM = Nothing
   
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


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearData
   Call SetSmartTab(CA_TAB_REQUEST)
   
   mMainMode = Add
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).Enabled Then
      optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True
      optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).SetFocus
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mMainMode = Edit
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtF102No.Enabled And txtF102No.Visible Then
      txtF102No.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim mVSP As SVSP
Dim frmPrev As frmPreview
Dim mReport As clsRptEMSFA01

   Set frmPrev = New frmPreview
   Set mReport = New clsRptEMSFA01
   
   Load frmPrev
   Set mVSP = frmPrev.mSVSP
   Set mReport.SetVsp = mVSP

   mReport.P_F102_ID = mF102ID
         
   If mReport.ShowData Then
      Call Openform_Child(frmPrev, frmMain.hwnd, True)
   End If
   
   Set mVSP = Nothing
   Set mReport = Nothing
   Set frmPrev = Nothing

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'AUN Modified At 2012-03-29
   Dim i As Integer
   For i = 0 To 6 '6(7-1) คือจำนวนของ Box Date ที่ใช้สำหรับตรวจสอบ
      If Not CheckValueDate(i) Then
        GoTo BEFORE_EXIT
      End If
   Next i
   'END AUN
   
   If Not ExecuteData Then
      GoTo BEFORE_EXIT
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mMainMode
      Case Add
         Call ClearData
         mMainMode = Initial
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
      Case Edit
         txtF102No.Text = mF102No
         Call ClearData(True)
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
   End Select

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
   
   RaiseEvent UnloadForm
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

Private Function GetMaxOrderNo() As Long
On Error GoTo ErrHandle
   Dim i As Integer
   Dim max As Long
   For i = 1 To mCArray.ItemCount
      If val(mCArray(i, GCOL.C_ORDER_NO)) > max Then
         max = val(mCArray(i, GCOL.C_ORDER_NO))
      End If
   Next i
   max = max + 1
   
   GetMaxOrderNo = max
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMaxOrderNo")
   Err.Raise gErrhandler.LastErrNo, "GetMaxOrderNo", gErrhandler.LastErrMsg
End Function

Private Sub cmdAddItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   
   mSubMode = Add
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtOrderNo.Enabled And txtOrderNo.Visible Then
      txtOrderNo.Text = GetMaxOrderNo
   End If
   With txtOfficeMatCode
     If .Visible And .Enabled Then .SetFocus
   End With
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lngCurrentRow As Long
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   lngCurrentRow = grdData.row
   
   mCArray(grdData.row, GCOL.C_ORDER_NO) = txtOrderNo.Text
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_NAME) = mClsOM.P_OFFICE_MAT_TYPE_NAME
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_CODE) = txtOfficeMatCode.Text
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_NAME) = txtOfficeMatName.Text
   mCArray(grdData.row, GCOL.C_UNIT_SHORT_NAME) = mClsOM.P_UNIT_SHORT_NAME
   mCArray(grdData.row, GCOL.C_QUANTITY) = txtQuantity.Text
   
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_ID) = txtOfficeMatCode.id
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_ID) = mClsOM.P_OFFICE_MAT_TYPE_ID
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_CODE) = mClsOM.P_OFFICE_MAT_TYPE_CODE
   mCArray(grdData.row, GCOL.C_UNIT_ID) = mClsOM.P_UNIT_ID
   mCArray(grdData.row, GCOL.C_UNIT_CODE) = mClsOM.P_UNIT_CODE
   mCArray(grdData.row, GCOL.C_UNIT_NAME) = mClsOM.P_UNIT_NAME
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_ID) = mClsOM.P_OFFICE_MAT_MAKE_ID
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_CODE) = mClsOM.P_OFFICE_MAT_MAKE_CODE
   mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_NAME) = mClsOM.P_OFFICE_MAT_MAKE_NAME
   
   mCGridEx.Rebind
   grdData.row = lngCurrentRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการเบิกพัสดุ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Call SortOrder(True)
   
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   End If
   
   mCGridEx.Rebind
   
   Call FillDetail
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim strData(GCOL.C_COUNT) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   strData(GCOL.C_ORDER_NO) = txtOrderNo.Text
   strData(GCOL.C_OFFICE_MAT_TYPE_NAME) = mClsOM.P_OFFICE_MAT_TYPE_NAME
   strData(GCOL.C_OFFICE_MAT_CODE) = txtOfficeMatCode.Text
   strData(GCOL.C_OFFICE_MAT_NAME) = txtOfficeMatName.Text
   strData(GCOL.C_UNIT_SHORT_NAME) = mClsOM.P_UNIT_SHORT_NAME
   strData(GCOL.C_QUANTITY) = txtQuantity.Text
   
   strData(GCOL.C_OFFICE_MAT_ID) = txtOfficeMatCode.id
   strData(GCOL.C_OFFICE_MAT_TYPE_ID) = mClsOM.P_OFFICE_MAT_TYPE_ID
   strData(GCOL.C_OFFICE_MAT_TYPE_CODE) = mClsOM.P_OFFICE_MAT_TYPE_CODE
   strData(GCOL.C_UNIT_ID) = mClsOM.P_UNIT_ID
   strData(GCOL.C_UNIT_CODE) = mClsOM.P_UNIT_CODE
   strData(GCOL.C_UNIT_NAME) = mClsOM.P_UNIT_NAME
   strData(GCOL.C_OFFICE_MAT_MAKE_ID) = mClsOM.P_OFFICE_MAT_MAKE_ID
   strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = mClsOM.P_OFFICE_MAT_MAKE_CODE
   strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = mClsOM.P_OFFICE_MAT_MAKE_NAME
   
   mCArray.Add (strData)
   mCGridEx.Rebind
   grdData.row = mCArray.ItemCount
   
   Dim strOrderNo As String
   strOrderNo = txtOrderNo.Text
   
   Call ClearSubData
   
   mLock.UnlockUI
   If txtOrderNo.Enabled And txtOrderNo.Visible Then
      txtOrderNo.Text = GetMaxOrderNo
   End If
   If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
      txtOfficeMatCode.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   mCGridEx.Rebind
   Call FillDetail
   
   mSubMode = Ready
   Call SetLocalMode
   
   mLock.UnlockUI
   If cmdAddItem.Enabled And cmdAddItem.Visible Then
      cmdAddItem.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF102No_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdF102No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'AUN Modified At 2012-03-29
Private Function CheckValueDate(Index As Integer)
On Error GoTo ErrHandle
    
    CheckValueDate = False
    
    Dim i As Integer
    Dim tmpIndex As Integer
    Dim Size As Integer
    
    Dim sCaption(0 To 6) As String
    sCaption(0) = lblDate(0).Caption 'วันที่ใบเบิก
    sCaption(1) = fraRequest.Caption 'ผู้เบิก
    sCaption(2) = fraAppr.Caption    'ผู้อนุมัติให้เบิก
    sCaption(3) = fraApprPay.Caption 'จ่ายได้
    sCaption(4) = fraPay.Caption     'จ่ายเมื่อ
    sCaption(5) = fraAccount.Caption 'ลงบัญชีพัสดุเมื่อ
    sCaption(6) = fraReceive.Caption 'รับของเมื่อ
    
    Size = UBound(sCaption)
    
    For i = (Index + 1) To Size
      If i < 3 Then
        If InStr(1, mskDate(i).Text, "_") = 0 Then 'Check ว่าเป็น __/__/____ หรือเปล่า
          If Not Validate_Date_FromTo(mskDate(Index).Text, mskDate(i).Text, " " & sCaption(Index) & " ", " " & sCaption(i) & " ") Then
              mskDate(Index).Text = gConstMskDate 'Set Default ให้เป็น __/__/____
              GoTo BEFORE_EXIT
          End If
        End If
      End If
    Next i
    If Index > 0 Then
      If Index >= 3 Then
        tmpIndex = 2
      Else
        tmpIndex = Index - 1
      End If
      For i = tmpIndex To 0 Step -1
        If InStr(1, mskDate(i).Text, "_") = 0 Then 'Check ว่าเป็น __/__/____ หรือเปล่า
          If Not Validate_Date_FromTo(mskDate(i).Text, mskDate(Index).Text, " " & sCaption(i) & " ", " " & sCaption(Index) & " ") Then
            mskDate(Index).Text = gConstMskDate 'Set Default ให้เป็น __/__/____
            GoTo BEFORE_EXIT
          End If
        End If
      Next i
    End If
    
    CheckValueDate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckValueDate")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Function
'END AUN

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   Call CheckValueDate(Index) 'AUN Modified At 2012-03-29
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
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

Private Sub cmdOfficeMat_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not OnCmdOfficeMatClick(txtOfficeMatCode, txtOfficeMatName, FLAG_Y, mClsOM) Then
      GoTo BEFORE_EXIT
   End If
   
   txtOfficeMatTypeCode.Text = mClsOM.P_OFFICE_MAT_TYPE_CODE
   txtOfficeMatTypeName.Text = mClsOM.P_OFFICE_MAT_TYPE_NAME
   txtMatMakeCode.Text = mClsOM.P_OFFICE_MAT_MAKE_CODE
   txtMatMakeName.Text = mClsOM.P_OFFICE_MAT_MAKE_NAME

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOfficeMat_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboApprName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtApprPos.Text = cboApprName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtApprPos.Text = cboApprName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReceiveName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReceivePos.Text = cboReceiveName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReceiveName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReceivePos.Text = cboReceiveName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRequestName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtRequestPos.Text = cboRequestName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRequestName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRequestName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtRequestPos.Text = cboRequestName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRequestName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkFlagApproval_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case chkFlagApproval.value
      Case CHECKED
         ' Do Nothing
      Case Unchecked
         mskDate(CA_APPR_DATE).Text = gConstMskDate
   End Select
   
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagApproval_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetSmartTab(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF102No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData(True)
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF102No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF102No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF102No.Text, lblF102No.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_REQUEST)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF102No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOfficeMatName.Text = ""
   txtOfficeMatCode.id = ""
   txtOfficeMatTypeCode.Text = ""
   txtOfficeMatTypeName.Text = ""
   txtQuantity.Text = ""
   txtMatMakeCode.Text = ""
   txtMatMakeName.Text = ""
   
   Set mClsOM = New clsOfficeMat
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatCode.Text, lblOfficeMat.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
         txtOfficeMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOfficeMat(txtOfficeMatCode, txtOfficeMatName, mClsOM) Then
      mLock.UnlockUI
      If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
         txtOfficeMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOfficeMatTypeCode.Text = mClsOM.P_OFFICE_MAT_TYPE_CODE
   txtOfficeMatTypeName.Text = mClsOM.P_OFFICE_MAT_TYPE_NAME
   txtMatMakeCode.Text = mClsOM.P_OFFICE_MAT_MAKE_CODE
   txtMatMakeName.Text = mClsOM.P_OFFICE_MAT_MAKE_NAME

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 14, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_NAME", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGridPay()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridExPay = New CGridEX
   Set mCArrayPay = New CgrdArray

   Call Grid_Init_Default(grdDataPay, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายจากคลัง", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายโดยซื้อใหม่", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 18, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 12, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdDataPay, m_GXColumns, m_TotalWidth)
   Call mCArrayPay.init(GCOL_P.C_COUNT)
   Call mCGridExPay.InitObject(grdDataPay, mCArrayPay, , False)

   mCGridExPay.AutoSortColumn = False
   mCGridExPay.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGridPay")
   Err.Raise gErrhandler.LastErrNo, "InitialGridPay", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtCreateDatetime.alignment = vbCenter
   txtUpdateDatetime.alignment = vbCenter
   
   cboRequestName.Clone = gCboOfficer
   cboRequestName.LockLevel = cbsOffice
   
   cboPayApprName.Clone = gCboOfficer
   cboPayApprName.LockLevel = cbsOffice
   
   cboAccountName.Clone = gCboOfficer
   cboAccountName.LockLevel = cbsOffice
   
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
   
   cboPayName.Clone = gCboOfficer
   cboPayName.LockLevel = cbsOffice
   
   cboReceiveName.Clone = gCboOfficer
   cboReceiveName.LockLevel = cbsOffice
   
   txtOrderNo.InputStyle = eNumberHasComma
   txtQuantity.InputStyle = eNumberHasComma
   
   txtF102No.MaxLength = 20
   txtSectionName.MaxLength = 100
   txtSectionFrom.MaxLength = 100
   txtSectionTo.MaxLength = 100
   txtRemark.MaxLength = 250
   txtOfficeMatTypeCode.MaxLength = 2
   txtOfficeMatCode.MaxLength = 20
   txtRequestPos.MaxLength = 100
   txtApprPos.MaxLength = 100
   txtReceiveDetail.MaxLength = 50
   txtReceivePos.MaxLength = 100
   
   txtOrderNo.MaxValue = 999999
   txtQuantity.MaxValue = 999999
   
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
   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).tabIndex = Index
   Index = Index + 1
   optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).tabIndex = Index
   Index = Index + 1
   txtF102No.tabIndex = Index
   Index = Index + 1
   cmdF102No.tabIndex = Index
   Index = Index + 1
   mskDate(CA_F102_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F102_DATE).tabIndex = Index
   Index = Index + 1
   txtSectionName.tabIndex = Index
   Index = Index + 1
   txtSectionFrom.tabIndex = Index
   Index = Index + 1
   txtSectionTo.tabIndex = Index
   Index = Index + 1
   txtRemark.tabIndex = Index
   Index = Index + 1
   SmartTab.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   txtOrderNo.tabIndex = Index
   Index = Index + 1
   txtOfficeMatTypeCode.tabIndex = Index
   Index = Index + 1
   txtOfficeMatTypeName.tabIndex = Index
   Index = Index + 1
   txtOfficeMatCode.tabIndex = Index
   Index = Index + 1
   cmdOfficeMat.tabIndex = Index
   Index = Index + 1
   txtOfficeMatName.tabIndex = Index
   Index = Index + 1
   txtQuantity.tabIndex = Index
   Index = Index + 1
   cmdAddItem.tabIndex = Index
   Index = Index + 1
   cmdEditItem.tabIndex = Index
   Index = Index + 1
   cmdDeleteItem.tabIndex = Index
   Index = Index + 1
   cmdSaveItem.tabIndex = Index
   Index = Index + 1
   cmdCancelItem.tabIndex = Index
   Index = Index + 1
   cboRequestName.tabIndex = Index
   Index = Index + 1
   txtRequestPos.tabIndex = Index
   Index = Index + 1
   mskDate(CA_REQUEST_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_REQUEST_DATE).tabIndex = Index
   Index = Index + 1
   cboPayApprName.tabIndex = Index
   Index = Index + 1
   mskDate(CA_PAY_APPR_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_PAY_APPR_DATE).tabIndex = Index
   Index = Index + 1
   mskDate(CA_ACCOUNT_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_ACCOUNT_DATE).tabIndex = Index
   Index = Index + 1
   cboAccountName.tabIndex = Index
   Index = Index + 1
   chkFlagApproval.tabIndex = Index
   Index = Index + 1
   cboApprName.tabIndex = Index
   Index = Index + 1
   txtApprPos.tabIndex = Index
   Index = Index + 1
   mskDate(CA_APPR_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_APPR_DATE).tabIndex = Index
   Index = Index + 1
   mskDate(CA_PAY_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_PAY_DATE).tabIndex = Index
   Index = Index + 1
   cboPayName.tabIndex = Index
   Index = Index + 1
   mskDate(CA_RECEIVE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_RECEIVE_DATE).tabIndex = Index
   Index = Index + 1
   txtReceiveDetail.tabIndex = Index
   Index = Index + 1
   cboReceiveName.tabIndex = Index
   Index = Index + 1
   txtReceivePos.tabIndex = Index
   Index = Index + 1
   grdDataPay.tabIndex = Index
   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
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
   cmdF102No.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdEditCancel.tag = "CLOSE"
   
   Call InitForm_Style(Me)
   
   SmartTab.AddMenu TAB_REQUEST_NAME
   SmartTab.AddMenu TAB_SIGN_NAME
   SmartTab.AddMenu TAB_PAY_NAME
   SmartTab.ShowMenu
   Call SetSmartTab(CA_TAB_REQUEST)
   
   Set mClsOM = New clsOfficeMat

   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True
   mSTATUS = ""
   lblStatus.Caption = ""
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional ByVal pClearOption As Boolean = False)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
            If pClearOption Then
               If obj.Name <> txtF102No.Name Then
                  obj.Text = ""
                  obj.tag = ""
                  obj.id = ""
               End If
            Else
               obj.Text = ""
               obj.tag = ""
               obj.id = ""
            End If
      ElseIf TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = Unchecked
      End If
   Next
   
   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True
   mSTATUS = ""
   lblStatus.Caption = ""
   
   mCArray.Clear
   mCGridEx.Rebind
   mCArrayPay.Clear
   mCGridExPay.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle
   
   txtOrderNo.Text = ""
   txtOfficeMatTypeCode.Text = ""
   txtOfficeMatTypeCode.id = ""
   txtOfficeMatTypeName.Text = ""
   txtOfficeMatCode.Text = ""
   txtOfficeMatCode.id = ""
   txtOfficeMatName.Text = ""
   txtMatMakeCode.Text = ""
   txtMatMakeName.Text = ""
   txtQuantity.Text = ""
   
   Set mClsOM = New clsOfficeMat
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtOrderNo.Text = mCArray(grdData.row, GCOL.C_ORDER_NO)
   txtOfficeMatCode.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_CODE)
   txtOfficeMatCode.id = mCArray(grdData.row, GCOL.C_OFFICE_MAT_ID)
   txtOfficeMatName.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_NAME)
   txtOfficeMatTypeCode.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_CODE)
   txtOfficeMatTypeCode.id = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_ID)
   txtOfficeMatTypeName.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_NAME)
   txtMatMakeCode.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_CODE)
   txtMatMakeName.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_NAME)
   txtQuantity.Text = mCArray(grdData.row, GCOL.C_QUANTITY)
   
   Set mClsOM = New clsOfficeMat
   mClsOM.P_OFFICE_MAT_ID = mCArray(grdData.row, GCOL.C_OFFICE_MAT_ID)
   mClsOM.P_OFFICE_MAT_CODE = mCArray(grdData.row, GCOL.C_OFFICE_MAT_CODE)
   mClsOM.P_OFFICE_MAT_NAME = mCArray(grdData.row, GCOL.C_OFFICE_MAT_NAME)
   mClsOM.P_OFFICE_MAT_TYPE_ID = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_ID)
   mClsOM.P_OFFICE_MAT_TYPE_CODE = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_CODE)
   mClsOM.P_OFFICE_MAT_TYPE_NAME = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_NAME)
   mClsOM.P_UNIT_ID = mCArray(grdData.row, GCOL.C_UNIT_ID)
   mClsOM.P_UNIT_CODE = mCArray(grdData.row, GCOL.C_UNIT_CODE)
   mClsOM.P_UNIT_SHORT_NAME = mCArray(grdData.row, GCOL.C_UNIT_SHORT_NAME)
   mClsOM.P_UNIT_NAME = mCArray(grdData.row, GCOL.C_UNIT_NAME)
   mClsOM.P_OFFICE_MAT_MAKE_ID = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_ID)
   mClsOM.P_OFFICE_MAT_MAKE_CODE = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_CODE)
   mClsOM.P_OFFICE_MAT_MAKE_NAME = mCArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   LoadData = False
   
   If Not GetF102 Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetail
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ExecuteData() As Boolean
On Error GoTo ErrHandle
   
   ExecuteData = False
   
   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mMainMode
      Case Add
         If Not InsertF102 Then
            GoTo BEFORE_EXIT
         End If
      Case Edit
         If Not UpdateF102 Then
            GoTo BEFORE_EXIT
         End If
   End Select
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   ExecuteData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExecuteData")
   Err.Raise gErrhandler.LastErrNo, "ExecuteData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
   
   DeleteData = False
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบเบิก"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteF102 Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   DeleteData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub SearchClick()
On Error GoTo ErrHandle

   Dim frmSearch As frmEMSSA41
   
   Set frmSearch = New frmEMSSA41
   Load frmSearch
   frmSearch.Show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtF102No.Text = frmSearch.P_F102_NO
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_REQUEST)

BEFORE_EXIT:
   If Not frmSearch Is Nothing Then Unload frmSearch: Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub SetSmartTab(Index As Integer)
On Error GoTo ErrHandle
   
   SmartTab.Click_Tab (Index)
   
   Select Case Index
      Case CA_TAB_REQUEST
         fraTab(CA_TAB_REQUEST).Visible = True
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_PAY).Visible = False
      Case CA_TAB_SIGN
         fraTab(CA_TAB_REQUEST).Visible = False
         fraTab(CA_TAB_SIGN).Visible = True
         fraTab(CA_TAB_PAY).Visible = False
      Case CA_TAB_PAY
         fraTab(CA_TAB_REQUEST).Visible = False
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_PAY).Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSmartTab")
   Err.Raise gErrhandler.LastErrNo, "SetSmartTab", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   ' MAIN MODE
   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF102No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF102No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F102_DATE).ForeColor = CONST_TEXT_BLACK
         lblSectionName.ForeColor = CONST_TEXT_BLACK
         lblSectionFrom.ForeColor = CONST_TEXT_BLACK
         lblSectionTo.ForeColor = CONST_TEXT_BLACK
         
         fraRequest.ForeColor = CONST_TEXT_BLACK
         fraAppr.ForeColor = CONST_TEXT_BLACK
         fraApprPay.ForeColor = CONST_TEXT_BLACK
         fraPay.ForeColor = CONST_TEXT_BLACK
         fraAccount.ForeColor = CONST_TEXT_BLACK
         fraReceive.ForeColor = CONST_TEXT_BLACK
         
         txtF102No.Locked = False
         grdDataPay.Enabled = True
         txtOfficeMatTypeCode.Locked = True
         txtOfficeMatTypeName.Locked = True
         txtOfficeMatName.Locked = False
         
         '------------- new 18/04/2555 ---------------
         chkCancel.Enabled = False
         chkCancelClose.Enabled = False
         txtCancelRemark.Locked = True
         cmdCancelClose.Visible = False
         cmdEditCancel.Visible = False
         cmdSaveClose.Visible = False
         '---------------------------------------------------
         
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF102No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF102No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F102_DATE).ForeColor = CONST_TEXT_BLACK
         lblSectionName.ForeColor = CONST_TEXT_BLACK
         lblSectionFrom.ForeColor = CONST_TEXT_BLACK
         lblSectionTo.ForeColor = CONST_TEXT_BLACK
         
         fraRequest.ForeColor = CONST_TEXT_BLACK
         fraAppr.ForeColor = CONST_TEXT_BLACK
         fraApprPay.ForeColor = CONST_TEXT_BLACK
         fraPay.ForeColor = CONST_TEXT_BLACK
         fraAccount.ForeColor = CONST_TEXT_BLACK
         fraReceive.ForeColor = CONST_TEXT_BLACK
         
         txtF102No.Locked = False
         grdDataPay.Enabled = True
         txtOfficeMatTypeCode.Locked = False
         txtOfficeMatTypeName.Locked = False
         txtOfficeMatName.Locked = False
         
      '------------- new 18/04/2555 ---------------
        chkCancel.Enabled = False
        chkCancelClose.Enabled = False
        txtCancelRemark.Locked = True
        cmdCancelClose.Visible = False
        cmdEditCancel.Visible = True
        cmdSaveClose.Visible = False
        '---------------------------------------------------
         
         Select Case mSTATUS
            Case F102_STATUS_APPROVE
               If mFlagPartialRec = FLAG_Y Then
                  cmdEdit.Enabled = False
                  cmdDelete.Enabled = False
               End If
               
                 '------------- new 18/04/2555 ---------------
                  cmdEditCancel.Enabled = True
                  '---------------------------------------------------
                  
            Case F102_STATUS_PROCUMENT, F102_STATUS_CLOSE, F102_STATUS_CANCEL
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
                  '------------- new 18/04/2555 --------------
                  cmdEditCancel.Visible = False
                  '---------------------------------------------------
         End Select
         
         
         
      ' ADD
      Case Add
         lblF102No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F102_DATE).ForeColor = CONST_TEXT_BLUE
         lblSectionName.ForeColor = CONST_TEXT_BLACK
         lblSectionFrom.ForeColor = CONST_TEXT_BLACK
         lblSectionTo.ForeColor = CONST_TEXT_BLACK
         
         optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).Enabled = True
         optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).Enabled = True
         txtF102No.Locked = False
         cmdF102No.Enabled = False
         mskDate(CA_F102_DATE).Enabled = True
         cmdDate(CA_F102_DATE).Enabled = True
         txtSectionName.Locked = False
         txtSectionFrom.Locked = False
         txtSectionTo.Locked = False
         txtRemark.Locked = False
         
         fraRequest.ForeColor = CONST_TEXT_BLUE
         fraAppr.ForeColor = CONST_TEXT_BLACK
         fraApprPay.ForeColor = CONST_TEXT_BLACK
         fraPay.ForeColor = CONST_TEXT_BLACK
         fraAccount.ForeColor = CONST_TEXT_BLACK
         fraReceive.ForeColor = CONST_TEXT_BLACK
         
         cboRequestName.Enabled = True
         txtRequestPos.Locked = False
         mskDate(CA_REQUEST_DATE).Enabled = True
         cmdDate(CA_REQUEST_DATE).Enabled = True
         chkFlagApproval.Enabled = True
         
         cboApprName.Enabled = True
         txtApprPos.Locked = False
         
          '------------- new 18/04/2555 ---------------
         chkCancel.Enabled = False
         chkCancelClose.Enabled = False
         txtCancelRemark.Locked = True
         cmdCancelClose.Visible = False
         cmdEditCancel.Visible = False
         cmdSaveClose.Visible = False
         '---------------------------------------------------
         
         Select Case chkFlagApproval.value
            Case CHECKED
               fraAppr.ForeColor = CONST_TEXT_BLUE
               mskDate(CA_APPR_DATE).Enabled = True
               cmdDate(CA_APPR_DATE).Enabled = True
            Case Unchecked
               fraAppr.ForeColor = CONST_TEXT_BLACK
               mskDate(CA_APPR_DATE).Enabled = False
               cmdDate(CA_APPR_DATE).Enabled = False
         End Select
           
         cboPayApprName.Enabled = True
         mskDate(CA_PAY_APPR_DATE).Enabled = True
         cmdDate(CA_PAY_APPR_DATE).Enabled = True
         mskDate(CA_PAY_DATE).Enabled = False
         cmdDate(CA_PAY_DATE).Enabled = False
         cboPayName.Enabled = False
         mskDate(CA_ACCOUNT_DATE).Enabled = True
         cmdDate(CA_ACCOUNT_DATE).Enabled = True
         cboAccountName.Enabled = True
         mskDate(CA_RECEIVE_DATE).Enabled = True
         cmdDate(CA_RECEIVE_DATE).Enabled = True
         txtReceiveDetail.Locked = False
         cboReceiveName.Enabled = True
         txtReceivePos.Locked = False
         
         grdDataPay.Enabled = True
         
      ' EDIT
      Case Edit
         lblF102No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F102_DATE).ForeColor = CONST_TEXT_BLUE
         lblSectionName.ForeColor = CONST_TEXT_BLACK
         lblSectionFrom.ForeColor = CONST_TEXT_BLACK
         lblSectionTo.ForeColor = CONST_TEXT_BLACK
         
         Select Case mFlagApproval
            Case FLAG_Y
               optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).Enabled = False
               optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).Enabled = False
            Case FLAG_N
               optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).Enabled = True
               optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).Enabled = True
         End Select
         
         txtF102No.Locked = False
         cmdF102No.Enabled = False
         mskDate(CA_F102_DATE).Enabled = True
         cmdDate(CA_F102_DATE).Enabled = True
         txtSectionName.Locked = False
         txtSectionFrom.Locked = False
         txtSectionTo.Locked = False
         txtRemark.Locked = False
         
         fraRequest.ForeColor = CONST_TEXT_BLUE
         fraAppr.ForeColor = CONST_TEXT_BLACK
         fraApprPay.ForeColor = CONST_TEXT_BLACK
         fraPay.ForeColor = CONST_TEXT_BLACK
         fraAccount.ForeColor = CONST_TEXT_BLACK
         fraReceive.ForeColor = CONST_TEXT_BLACK
         
         cboRequestName.Enabled = True
         txtRequestPos.Locked = False
         mskDate(CA_REQUEST_DATE).Enabled = True
         cmdDate(CA_REQUEST_DATE).Enabled = True
         chkFlagApproval.Enabled = True
         
         cboApprName.Enabled = True
         txtApprPos.Locked = False
         
         '------------- new 18/04/2555 ---------------
         chkCancel.Enabled = False
         chkCancelClose.Enabled = False
         txtCancelRemark.Locked = True
         cmdCancelClose.Visible = False
         cmdEditCancel.Visible = True
         cmdEditCancel.Enabled = False
         cmdSaveClose.Visible = False
         '---------------------------------------------------
               
         Select Case chkFlagApproval.value
            Case CHECKED
               fraAppr.ForeColor = CONST_TEXT_BLUE
               mskDate(CA_APPR_DATE).Enabled = True
               cmdDate(CA_APPR_DATE).Enabled = True
            Case Unchecked
               fraAppr.ForeColor = CONST_TEXT_BLACK
               mskDate(CA_APPR_DATE).Enabled = False
               cmdDate(CA_APPR_DATE).Enabled = False
         End Select
         
         cboPayApprName.Enabled = True
         mskDate(CA_PAY_APPR_DATE).Enabled = True
         cmdDate(CA_PAY_APPR_DATE).Enabled = True
         mskDate(CA_PAY_DATE).Enabled = False
         cmdDate(CA_PAY_DATE).Enabled = False
         cboPayName.Enabled = False
         mskDate(CA_ACCOUNT_DATE).Enabled = True
         cmdDate(CA_ACCOUNT_DATE).Enabled = True
         cboAccountName.Enabled = True
         mskDate(CA_RECEIVE_DATE).Enabled = True
         cmdDate(CA_RECEIVE_DATE).Enabled = True
         txtReceiveDetail.Locked = False
         cboReceiveName.Enabled = True
         txtReceivePos.Locked = False
         
         grdDataPay.Enabled = True
         
   End Select
   
   
   'SUB MODE
   Select Case mSubMode
      ' INITIAL
      Case Initial
         grdData.Enabled = True
         
         lblOrderNo.ForeColor = CONST_TEXT_BLACK
         lblOfficeMat.ForeColor = CONST_TEXT_BLACK
         lblQuantity.ForeColor = CONST_TEXT_BLACK
         
         txtOrderNo.Locked = True
         txtOfficeMatCode.Locked = True
         txtQuantity.Locked = True
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
      ' READY
      Case Ready
         grdData.Enabled = True
         
         If mSTATUS = F102_STATUS_OPEN Or mSTATUS = "" Then
            If mCArray.ItemCount <> 0 Then
               lblOrderNo.ForeColor = CONST_TEXT_BLUE
               lblOfficeMat.ForeColor = CONST_TEXT_BLUE
               lblQuantity.ForeColor = CONST_TEXT_BLUE
               
               txtOrderNo.Locked = False
               txtOfficeMatCode.Locked = False
               cmdOfficeMat.Enabled = True
               txtQuantity.Locked = False
               
               cmdAddItem.Visible = True
               cmdAddItem.Enabled = True
               cmdEditItem.Visible = True
               cmdEditItem.Enabled = True
               cmdDeleteItem.Visible = True
               cmdDeleteItem.Enabled = True
               cmdSaveItem.Visible = False
               cmdCancelItem.Visible = False
            Else
               lblOrderNo.ForeColor = CONST_TEXT_BLACK
               lblOfficeMat.ForeColor = CONST_TEXT_BLACK
               lblQuantity.ForeColor = CONST_TEXT_BLACK
               
               txtOrderNo.Locked = True
               txtOfficeMatCode.Locked = True
               cmdOfficeMat.Enabled = False
               txtQuantity.Locked = True
               
               cmdAddItem.Visible = True
               cmdAddItem.Enabled = True
               cmdEditItem.Visible = True
               cmdEditItem.Enabled = False
               cmdDeleteItem.Visible = True
               cmdDeleteItem.Enabled = False
               cmdSaveItem.Visible = False
               cmdCancelItem.Visible = False
            End If
         Else
            lblOrderNo.ForeColor = CONST_TEXT_BLACK
            lblOfficeMat.ForeColor = CONST_TEXT_BLACK
            lblQuantity.ForeColor = CONST_TEXT_BLACK
            
            txtOrderNo.Locked = True
            txtOfficeMatCode.Locked = True
            cmdOfficeMat.Enabled = False
            txtQuantity.Locked = True
            
            cmdAddItem.Visible = True
            cmdAddItem.Enabled = False
            cmdEditItem.Visible = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Visible = True
            cmdDeleteItem.Enabled = False
            cmdSaveItem.Visible = False
            cmdCancelItem.Visible = False
         End If
      
      ' ADD
      Case Add
         grdData.Enabled = False
         
         lblOrderNo.ForeColor = CONST_TEXT_BLUE
         lblOfficeMat.ForeColor = CONST_TEXT_BLUE
         lblQuantity.ForeColor = CONST_TEXT_BLUE
         
         txtOrderNo.Locked = False
         txtOfficeMatCode.Locked = False
         cmdOfficeMat.Enabled = True
         txtQuantity.Locked = False
         
         cmdAddItem.Visible = True
         cmdAddItem.Enabled = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = True
         cmdSaveItem.Enabled = True
         cmdCancelItem.Visible = True
         cmdCancelItem.Enabled = True
            
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetCloseMode()
On Error GoTo ErrHandle
        
      txtCancelRemark.Locked = False
      cmdCancelClose.Visible = True
      cmdCancelClose.Enabled = True
      cmdEditCancel.Visible = False
      cmdSaveClose.Visible = True
      cmdSaveClose.Enabled = True
   
     If mFlagPartialRec = FLAG_Y Then
           chkCancel.Enabled = True
           chkCancelClose.Enabled = False
    Else
          chkCancel.Enabled = False
          chkCancelClose.Enabled = True
    End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCloseMode")
   Err.Raise gErrhandler.LastErrNo, "SetCloseMode", gErrhandler.LastErrMsg
End Sub

Private Function EncodeFlagRequest() As String
On Error GoTo ErrHandle
   
   If optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True Then
      EncodeFlagRequest = FLAG_REQUEST_FOR_PAY
   ElseIf optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).value = True Then
      EncodeFlagRequest = FLAG_REQUEST_FOR_STOCK
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeFlagRequest")
   Err.Raise gErrhandler.LastErrNo, "EncodeFlagRequest", gErrhandler.LastErrMsg
End Function

Private Function EncodeFlagApproval() As String
On Error GoTo ErrHandle
   
   Select Case chkFlagApproval.value
      Case CHECKED
         EncodeFlagApproval = FLAG_Y
      Case Unchecked
         EncodeFlagApproval = FLAG_N
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeFlagApproval")
   Err.Raise gErrhandler.LastErrNo, "EncodeFlagApproval", gErrhandler.LastErrMsg
End Function

Private Function DecodeFlagRequest(obj As OptionButton, value As String) As Boolean
On Error GoTo ErrHandle
   
   If obj.Index = CA_FLAG_REQUEST_FOR_PAY Then
      Select Case value
         Case FLAG_REQUEST_FOR_PAY
            DecodeFlagRequest = True
         Case FLAG_REQUEST_FOR_STOCK
            DecodeFlagRequest = False
      End Select
   ElseIf obj.Index = CA_FLAG_REQUEST_FOR_STOCK Then
      Select Case value
         Case FLAG_REQUEST_FOR_PAY
            DecodeFlagRequest = False
         Case FLAG_REQUEST_FOR_STOCK
            DecodeFlagRequest = True
      End Select
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeFlagRequest")
   Err.Raise gErrhandler.LastErrNo, "DecodeFlagRequest", gErrhandler.LastErrMsg
End Function

Private Function DecodeFlagApproval(value As String) As OLE_TRISTATE
On Error GoTo ErrHandle
   
   Select Case value
      Case FLAG_Y
         DecodeFlagApproval = CHECKED
      Case FLAG_N
         DecodeFlagApproval = Unchecked
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeFlagApproval")
   Err.Raise gErrhandler.LastErrNo, "DecodeFlagApproval", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   
   ValidateSubData = False
   
   If Not ValidateOrderNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatCode.Text, lblOfficeMat.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
         txtOfficeMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Len(txtOfficeMatCode.id) = 0 Then
         If Not GetOfficeMat(txtOfficeMatCode, txtOfficeMatName, mClsOM) Then
            mLock.UnlockUI
            If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
               txtOfficeMatCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         txtOfficeMatTypeCode.Text = mClsOM.P_OFFICE_MAT_TYPE_CODE
         txtOfficeMatTypeName.Text = mClsOM.P_OFFICE_MAT_TYPE_NAME
         txtMatMakeCode.Text = mClsOM.P_OFFICE_MAT_MAKE_CODE
         txtMatMakeName.Text = mClsOM.P_OFFICE_MAT_MAKE_NAME
      End If
   End If
   
   If Not AccValidate_Number(txtQuantity.Text, lblQuantity.Caption, True, True) Then
      mLock.UnlockUI
      If txtQuantity.Enabled And txtQuantity.Visible Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case mSubMode
      Case Add
         For i = 1 To mCArray.ItemCount
            If txtOfficeMatCode.id = mCArray(i, GCOL.C_OFFICE_MAT_ID) Then
               MsgBox GetMsg(Duplicate_Data, "รายการเบิกพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
                  txtOfficeMatCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         Next i
      Case Ready
         For i = 1 To mCArray.ItemCount
            If i <> grdData.row Then
               If txtOfficeMatCode.id = mCArray(i, GCOL.C_OFFICE_MAT_ID) Then
                  MsgBox GetMsg(Duplicate_Data, "รายการเบิกพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
                     txtOfficeMatCode.SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
            End If
         Next i
   End Select
   
   Call SortOrder
   
   ValidateSubData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim blnCheck As Boolean
   Dim clsValidate As clsValidateCboOfficer
   
   ValidateMainData = False
   
   If optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = False And optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).value = False Then
      MsgBox GetMsg(Reguire_OptionButton, "ประเภทการเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).Enabled And optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).Visible Then
         optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = True
         optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF102No.Text, lblF102No.Caption, 1, 20, True) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_F102_DATE).Text, lblDate(CA_F102_DATE).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(CA_F102_DATE).Enabled And mskDate(CA_F102_DATE).Visible Then
         mskDate(CA_F102_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSectionName.Text, lblSectionName.Caption, 1, 100, False) Then
      mLock.UnlockUI
      If txtSectionName.Enabled And txtSectionName.Visible Then
         txtSectionName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSectionFrom.Text, lblSectionFrom.Caption, 1, 100, False) Then
      mLock.UnlockUI
      If txtSectionFrom.Enabled And txtSectionFrom.Visible Then
         txtSectionFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSectionTo.Text, lblSectionTo.Caption, 1, 100, False) Then
      mLock.UnlockUI
      If txtSectionTo.Enabled And txtSectionTo.Visible Then
         txtSectionTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark.Text, lblRemark.Caption, 1, 250, False) Then
      mLock.UnlockUI
      If txtRemark.Enabled And txtRemark.Visible Then
         txtRemark.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Require_Data_InGrid, "รายการเบิกพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REQUEST)
      If cmdAddItem.Enabled And cmdAddItem.Visible Then
         cmdAddItem.SetFocus
      ElseIf txtOrderNo.Enabled And txtOrderNo.Visible Then
         txtOrderNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'ผู้เบิก
   If Not AccValidate_Lengh(cboRequestName.Text, "ผู้เบิก", 1, 100, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboRequestName.Enabled And cboRequestName.Visible Then
         cboRequestName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRequestPos.Text, "ตำแหน่งผู้เบิก", 1, 100, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtRequestPos.Enabled And txtRequestPos.Visible Then
         txtRequestPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_REQUEST_DATE).Text, "วันที่เบิก", True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_REQUEST_DATE).Enabled And mskDate(CA_REQUEST_DATE).Visible Then
         mskDate(CA_REQUEST_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CA_REQUEST_DATE).Text, mskDate(CA_F102_DATE).Text, "วันที่เบิก", "วันที่ใบเบิก", DATECMP_LESSER) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_REQUEST_DATE).Enabled And mskDate(CA_REQUEST_DATE).Visible Then
         mskDate(CA_REQUEST_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'ผู้อนุมัติให้เบิก
   If chkFlagApproval.value = CHECKED Then
      If Not AccValidate_Lengh(cboApprName.Text, "ผู้อนุมัติให้เบิก", 1, 100, True) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If cboApprName.Enabled And cboApprName.Visible Then
            cboApprName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Lengh(txtApprPos.Text, "ตำแหน่งผู้อนุมัติให้เบิก", 1, 100, True) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If txtApprPos.Enabled And txtApprPos.Visible Then
            txtApprPos.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date(mskDate(CA_APPR_DATE).Text, "วันที่อนุมัติให้เบิก", True, True) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_APPR_DATE).Enabled And mskDate(CA_APPR_DATE).Visible Then
            mskDate(CA_APPR_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskDate(CA_APPR_DATE).Text, mskDate(CA_REQUEST_DATE).Text, "วันที่อนุมัติให้เบิก", "วันที่เบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_APPR_DATE).Enabled And mskDate(CA_APPR_DATE).Visible Then
            mskDate(CA_APPR_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'จ่ายได้
   If Not AccValidate_Lengh(cboPayApprName.Text, lblApprPayName.Caption, 1, 100, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboPayApprName.Enabled And cboPayApprName.Visible Then
         cboPayApprName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_PAY_APPR_DATE).Text, "วันที่จ่ายได้", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_PAY_APPR_DATE).Enabled And mskDate(CA_PAY_APPR_DATE).Visible Then
         mskDate(CA_PAY_APPR_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_PAY_APPR_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_PAY_APPR_DATE).Text, mskDate(CA_F102_DATE).Text, "วันที่จ่ายได้", "วันที่ใบเบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_PAY_APPR_DATE).Enabled And mskDate(CA_PAY_APPR_DATE).Visible Then
            mskDate(CA_PAY_APPR_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'จ่ายเมื่อ
   
   'ลงบัญชีพัสดุเมื่อ
   If Not AccValidate_Date(mskDate(CA_ACCOUNT_DATE).Text, "วันที่ลงบัญชีพัสดุ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_ACCOUNT_DATE).Enabled And mskDate(CA_ACCOUNT_DATE).Visible Then
         mskDate(CA_ACCOUNT_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_ACCOUNT_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_ACCOUNT_DATE).Text, mskDate(CA_F102_DATE).Text, "วันที่ลงบัญชีพัสดุ", "วันที่ใบเบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_ACCOUNT_DATE).Enabled And mskDate(CA_ACCOUNT_DATE).Visible Then
            mskDate(CA_ACCOUNT_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(cboAccountName.Text, lblAccountName.Caption, 1, 100, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboAccountName.Enabled And cboAccountName.Visible Then
         cboAccountName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'รับของเมื่อ
   If Not AccValidate_Date(mskDate(CA_RECEIVE_DATE).Text, "วันที่รับของ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_RECEIVE_DATE).Enabled And mskDate(CA_RECEIVE_DATE).Visible Then
         mskDate(CA_RECEIVE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_RECEIVE_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_RECEIVE_DATE).Text, mskDate(CA_F102_DATE).Text, "วันที่รับของ", "วันที่ใบเบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_RECEIVE_DATE).Enabled And mskDate(CA_RECEIVE_DATE).Visible Then
            mskDate(CA_RECEIVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtReceiveDetail.Text, lblReceiveDetail.Caption, 1, 50, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtReceiveDetail.Enabled And txtReceiveDetail.Visible Then
         txtReceiveDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboReceiveName.Text)) <> 0 Or Len(Trim$(txtReceivePos.Text)) <> 0 Then
      blnCheck = True
   Else
      blnCheck = False
   End If
   
   If Not AccValidate_Lengh(cboReceiveName.Text, lblReceiveName.Caption, 1, 100, blnCheck) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboReceiveName.Enabled And cboReceiveName.Visible Then
         cboReceiveName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtReceivePos.Text, "ตำแหน่งผู้รับของ", 1, 100, blnCheck) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtReceivePos.Enabled And txtReceivePos.Visible Then
         txtReceivePos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   Set clsValidate = New clsValidateCboOfficer
   Call clsValidate.AddCombo(cboRequestName)
   Call clsValidate.AddCombo(cboApprName)
   Call clsValidate.AddCombo(cboPayApprName)
   Call clsValidate.AddCombo(cboPayName)
   Call clsValidate.AddCombo(cboAccountName)
   Call clsValidate.AddCombo(cboReceiveName)
   If Not clsValidate.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateOrderNo() As Boolean
On Error GoTo ErrHandle
   
   Dim lngMaxOrderNo As Long
   
   ValidateOrderNo = False
   
   If Not AccValidate_Number(txtOrderNo.Text, lblOrderNo.Caption, True, True) Then
      mLock.UnlockUI
      If txtOrderNo.Enabled And txtOrderNo.Visible Then
         txtOrderNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case mSubMode
      Case Add
         lngMaxOrderNo = mCArray.ItemCount + 1
      Case Ready
         lngMaxOrderNo = mCArray.ItemCount
   End Select
   
   If CLng(txtOrderNo.Text) > lngMaxOrderNo Then
      MsgBox GetMsg(Invalid_Data, lblOrderNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtOrderNo.Enabled And txtOrderNo.Visible Then
         txtOrderNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateOrderNo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrderNo")
   Err.Raise gErrhandler.LastErrNo, "ValidateOrderNo", gErrhandler.LastErrMsg
End Function

Private Sub SortOrder(Optional ByVal pSortDelete As Boolean = False)
On Error GoTo ErrHandle
   
   Dim strSortType As String
   Dim lngMaxOrderNo As Long
   Dim lngNewOrderNo As Long
   Dim lngOldOrderNo As Long
   Dim lngCurrentOrderNo As Long
   Dim i As Long
   
   If Not pSortDelete Then
      lngNewOrderNo = CLng(txtOrderNo.Text)
      
      Select Case mSubMode
         Case Add
            lngMaxOrderNo = mCArray.ItemCount + 1
         Case Ready
            lngMaxOrderNo = mCArray.ItemCount
      End Select
      
      If lngNewOrderNo = 1 Then
         strSortType = SORT_TYPE_FIRST
      ElseIf lngNewOrderNo = lngMaxOrderNo Then
         strSortType = SORT_TYPE_LAST
      Else
         strSortType = SORT_TYPE_MID
      End If
      
      Select Case mSubMode
         'เพิ่มรายการ
         Case Add
            Select Case strSortType
               Case SORT_TYPE_FIRST
                  For i = 1 To mCArray.ItemCount
                     lngCurrentOrderNo = CLng(mCArray(i, GCOL.C_ORDER_NO))
                     mCArray(i, GCOL.C_ORDER_NO) = Format_Number(lngCurrentOrderNo + 1, 0, True)
                  Next i
               Case SORT_TYPE_MID
                  For i = 1 To mCArray.ItemCount
                     lngCurrentOrderNo = CLng(mCArray(i, GCOL.C_ORDER_NO))
                     If lngCurrentOrderNo >= lngNewOrderNo Then
                        mCArray(i, GCOL.C_ORDER_NO) = Format_Number(lngCurrentOrderNo + 1, 0, True)
                     End If
                  Next i
               Case SORT_TYPE_LAST
                  'ไม่เปลี่ยนแปลง
            End Select
         
         'แก้ไขรายการ
         Case Ready
            lngOldOrderNo = CLng(mCArray(grdData.row, GCOL.C_ORDER_NO))
            
            Select Case strSortType
               Case SORT_TYPE_FIRST, SORT_TYPE_MID, SORT_TYPE_LAST
                  For i = 1 To mCArray.ItemCount
                     If i <> grdData.row Then
                        If lngOldOrderNo <> lngNewOrderNo Then
                           lngCurrentOrderNo = CLng(mCArray(i, GCOL.C_ORDER_NO))
                           If lngOldOrderNo > lngNewOrderNo Then
                              If lngCurrentOrderNo < lngOldOrderNo And lngCurrentOrderNo >= lngNewOrderNo Then
                                 mCArray(i, GCOL.C_ORDER_NO) = Format_Number(lngCurrentOrderNo + 1, 0, True)
                              End If
                           ElseIf lngOldOrderNo < lngNewOrderNo Then
                              If lngCurrentOrderNo > lngOldOrderNo And lngCurrentOrderNo <= lngNewOrderNo Then
                                 mCArray(i, GCOL.C_ORDER_NO) = Format_Number(lngCurrentOrderNo - 1, 0, True)
                              End If
                           End If
                        End If
                     End If
                  Next i
            End Select
      End Select
   Else
      'ลบรายการ
      lngOldOrderNo = CLng(mCArray(grdData.row, GCOL.C_ORDER_NO))
      
      If lngOldOrderNo = 1 Then
         strSortType = SORT_TYPE_FIRST
      ElseIf lngOldOrderNo = mCArray.ItemCount Then
         strSortType = SORT_TYPE_LAST
      Else
         strSortType = SORT_TYPE_MID
      End If
      
      Select Case strSortType
         Case SORT_TYPE_FIRST
            For i = 1 To mCArray.ItemCount
               If i <> grdData.row Then
                  lngCurrentOrderNo = CLng(mCArray(i, GCOL.C_ORDER_NO))
                  mCArray(i, GCOL.C_ORDER_NO) = Format_Number(lngCurrentOrderNo - 1, 0, True)
               End If
            Next i
         Case SORT_TYPE_MID
            For i = 1 To mCArray.ItemCount
               If i <> grdData.row Then
                  lngCurrentOrderNo = CLng(mCArray(i, GCOL.C_ORDER_NO))
                  If lngCurrentOrderNo > lngOldOrderNo Then
                     mCArray(i, GCOL.C_ORDER_NO) = Format_Number(lngCurrentOrderNo - 1, 0, True)
                  End If
               End If
            Next i
         Case SORT_TYPE_LAST
            'ไม่เปลี่ยนแปลง
      End Select
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SortOrder")
   Err.Raise gErrhandler.LastErrNo, "SortOrder", gErrhandler.LastErrMsg
End Sub

Private Function GetF102() As Boolean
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
   Dim lngRowCountP As Long
   Dim lngColCountP As Long
   Dim strDataP() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   Dim lngSequence As Long
   
   Dim strServiceOption As String
   Dim strOrgID As String
   Dim strF102No As String
   Dim flagCancelRec As String
   
   GetF102 = False
   
   strServiceName = "E10_GetF102"
   
   mCArray.Clear
   mCGridEx.Rebind
   Call ClearSubData
   mCArrayPay.Clear
   mCGridExPay.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_C
   strOrgID = gUser.ORG_ID
   strF102No = txtF102No.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   txtF102No.Text = SASDGetValue(gSaSc, lngSout, "F102_NO")
   mF102No = txtF102No.Text
   mF102ID = SASDGetValue(gSaSc, lngSout, "F102_ID")
   mskDate(CA_F102_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F102_DATE"))
   
   strTmp = SASDGetValue(gSaSc, lngSout, "FLAG_REQUEST")
   optFlagRequest(CA_FLAG_REQUEST_FOR_PAY).value = DecodeFlagRequest(optFlagRequest(CA_FLAG_REQUEST_FOR_PAY), strTmp)
   optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK).value = DecodeFlagRequest(optFlagRequest(CA_FLAG_REQUEST_FOR_STOCK), strTmp)
   
   txtSectionName.Text = SASDGetValue(gSaSc, lngSout, "SECTION_NAME")
   txtSectionFrom.Text = SASDGetValue(gSaSc, lngSout, "SECTION_FROM")
   txtSectionTo.Text = SASDGetValue(gSaSc, lngSout, "SECTION_TO")
   txtRemark.Text = SASDGetValue(gSaSc, lngSout, "REMARK")
   
   mSTATUS = SASDGetValue(gSaSc, lngSout, "STATUS")
   mPurchaseDesc = SASDGetValue(gSaSc, lngSout, "PURCHASE_DESC")
   mFlagPartialRec = SASDGetValue(gSaSc, lngSout, "FLAG_PARTIAL_REC")
'   lblStatus.Caption = "สถานะ - " & GetF102StatusDesc(mStatus, mPurchaseDesc, mFlagPartialRec)
   
   cboRequestName.Text = SASDGetValue(gSaSc, lngSout, "REQUEST_NAME")
   txtRequestPos.Text = SASDGetValue(gSaSc, lngSout, "REQUEST_POS")
   mskDate(CA_REQUEST_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "REQUEST_DATE"), , True)
   
   mFlagApproval = SASDGetValue(gSaSc, lngSout, "FLAG_APPROVAL")
   chkFlagApproval.value = DecodeFlagApproval(mFlagApproval)
   
   cboApprName.Text = SASDGetValue(gSaSc, lngSout, "APPR_NAME")
   txtApprPos.Text = SASDGetValue(gSaSc, lngSout, "APPR_POS")
   mskDate(CA_APPR_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "APPR_DATE"), , True)
   
   cboPayApprName.Text = SASDGetValue(gSaSc, lngSout, "PAY_APPR_NAME")
   mskDate(CA_PAY_APPR_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "PAY_APPR_DATE"), , True)
   
   mskDate(CA_PAY_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "PAY_DATE"), , True)
   cboPayName.Text = SASDGetValue(gSaSc, lngSout, "PAY_DESC")
   
   mskDate(CA_ACCOUNT_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "ACCOUNT_DATE"), , True)
   cboAccountName.Text = SASDGetValue(gSaSc, lngSout, "ACCOUNT_DESC")
   
   mskDate(CA_RECEIVE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE"), , True)
   txtReceiveDetail.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_DETAIL")
   cboReceiveName.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_NAME")
   txtReceivePos.Text = SASDGetValue(gSaSc, lngSout, "RECEIVE_POS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   '-------- add new 18/04/2555 ------------------------------------------------------------------------
   flagCancelRec = SASDGetValue(gSaSc, lngSout, "FLAG_CANCEL_REC")
   txtCancelRemark.Text = SASDGetValue(gSaSc, lngSout, "CANCEL_REMARK")
   
   lblStatus.Caption = "สถานะ - " & GetF102StatusDesc(mSTATUS, mPurchaseDesc, mFlagPartialRec, flagCancelRec)
   
   If flagCancelRec = FLAG_CANCEL_REC_PARTIAL Then
      chkCancel.value = CHECKED
      chkCancelClose.value = Unchecked
   ElseIf flagCancelRec = FLAG_CANCEL_PURCHASE Then
      chkCancel.value = Unchecked
      chkCancelClose.value = CHECKED
   Else
      chkCancel.value = Unchecked
      chkCancelClose.value = Unchecked
   End If
   
   '-----------------------------------------------------------------------------------------------------------------
   
   'รายการเบิกพัสดุ
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_ORDER_NO, "ORDER_NO")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_ORDER_NO) = Format_Number(.GetValue(GCOL.C_ORDER_NO), 0, True)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
         strData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         strData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   
   'รายการจ่ายพัสดุ
   lngRowCountP = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_P"))
   lngColCountP = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT_P"))
   
   ReDim strDataP(GCOL_P.C_COUNT) As String
   Set cls = New clsPipeData
   
   If lngRowCountP <> 0 Then
      With cls
         If Not .init(gSaSc, ColumnPipe, lngRowCountP, GCOL_P.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
               
         Call .SetValue(GCOL_P.C_OFFICE_MAT_ID, "OFFICE_MAT_ID_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE_P")
         Call .SetValue(GCOL_P.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME_P")
         Call .SetValue(GCOL_P.C_UNIT_ID, "UNIT_ID_P")
         Call .SetValue(GCOL_P.C_UNIT_CODE, "UNIT_CODE_P")
         Call .SetValue(GCOL_P.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME_P")
         Call .SetValue(GCOL_P.C_UNIT_NAME, "UNIT_NAME_P")
         Call .SetValue(GCOL_P.C_QUANTITY, "QUANTITY_P")
         Call .SetValue(GCOL_P.C_QUANTITY_STOCK, "QUANTITY_STOCK_P")
         Call .SetValue(GCOL_P.C_QUANTITY_PURCHASE, "QUANTITY_PURCHASE_P")
         Call .SetValue(GCOL_P.C_UNIT_PRICE, "UNIT_PRICE_P")
         Call .SetValue(GCOL_P.C_PAY_DATE, "PAY_DATE_P")
         
         lngSequence = 1
         strTmp = ""
         For i = 1 To lngRowCountP
            strDataP(GCOL_P.C_OFFICE_MAT_ID) = .GetValue(GCOL_P.C_OFFICE_MAT_ID)
            
            If strTmp <> strDataP(GCOL_P.C_OFFICE_MAT_ID) Then
               strDataP(GCOL_P.C_SEQUENCE) = i
               strDataP(GCOL_P.C_OFFICE_MAT_CODE) = .GetValue(GCOL_P.C_OFFICE_MAT_CODE)
               strDataP(GCOL_P.C_OFFICE_MAT_NAME) = .GetValue(GCOL_P.C_OFFICE_MAT_NAME)
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL_P.C_OFFICE_MAT_TYPE_ID)
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL_P.C_OFFICE_MAT_TYPE_CODE)
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL_P.C_OFFICE_MAT_TYPE_NAME)
               strDataP(GCOL_P.C_QUANTITY) = Format_Number(.GetValue(GCOL_P.C_QUANTITY), 0)
               strDataP(GCOL_P.C_UNIT_ID) = .GetValue(GCOL_P.C_UNIT_ID)
               strDataP(GCOL_P.C_UNIT_CODE) = .GetValue(GCOL_P.C_UNIT_CODE)
               strDataP(GCOL_P.C_UNIT_SHORT_NAME) = .GetValue(GCOL_P.C_UNIT_SHORT_NAME)
               strDataP(GCOL_P.C_UNIT_NAME) = .GetValue(GCOL_P.C_UNIT_NAME)
               
               lngSequence = lngSequence + 1
            Else
               strDataP(GCOL_P.C_SEQUENCE) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_CODE) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_NAME) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_ID) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_CODE) = ""
               strDataP(GCOL_P.C_OFFICE_MAT_TYPE_NAME) = ""
               strDataP(GCOL_P.C_QUANTITY) = ""
               strDataP(GCOL_P.C_UNIT_ID) = ""
               strDataP(GCOL_P.C_UNIT_CODE) = ""
               strDataP(GCOL_P.C_UNIT_SHORT_NAME) = ""
               strDataP(GCOL_P.C_UNIT_NAME) = ""
            End If
            strDataP(GCOL_P.C_QUANTITY_STOCK) = Format_Number(.GetValue(GCOL_P.C_QUANTITY_STOCK), 0)
            strDataP(GCOL_P.C_QUANTITY_PURCHASE) = Format_Number(.GetValue(GCOL_P.C_QUANTITY_PURCHASE), 0)
            strDataP(GCOL_P.C_UNIT_PRICE) = Format_Number(.GetValue(GCOL_P.C_UNIT_PRICE))
            strDataP(GCOL_P.C_PAY_DATE) = ThaiDate(.GetValue(GCOL_P.C_PAY_DATE))
            strDataP(GCOL_P.C_TOTAL_PRICE) = Format_Number(CDbl(strDataP(GCOL_P.C_QUANTITY_STOCK)) + CDbl(strDataP(GCOL_P.C_QUANTITY_PURCHASE)) * CDbl(strDataP(GCOL_P.C_UNIT_PRICE)))
            
            strTmp = strDataP(GCOL_P.C_OFFICE_MAT_ID)
            
            If Not mCArrayPay.Add(strDataP) Then
               GoTo BEFORE_EXIT
            End If
         Next i
      End With
      
      mCGridExPay.Rebind
      
   End If
   
   GetF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF102")
   Err.Raise gErrhandler.LastErrNo, "GetF102", gErrhandler.LastErrMsg
End Function

Private Function InsertF102() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   
   Dim strOrgID As String
   Dim strF102No As String
   Dim strF102Date As String
   Dim strBudgetYear As String
   Dim strFlagRequest As String
   Dim strSectionName As String
   Dim strSectionFrom As String
   Dim strSectionTo As String
   Dim strRemark As String
   Dim strRequestName As String
   Dim strRequestPos As String
   Dim strRequestDate As String
   Dim strFlagApproval As String
   Dim strApprName As String
   Dim strApprPos As String
   Dim strApprDate As String
   Dim strPayApprName As String
   Dim strPayApprDate As String
   Dim strAccountDate As String
   Dim strAccountDesc As String
   Dim strReceiveDate As String
   Dim strReceiveDetail As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   
   Dim strRowCount As String
   Dim strOfficeMatID As String
   Dim strOrderNo As String
   Dim strUnitID As String
   Dim strQuantity As String
   
   InsertF102 = False
   
   strServiceName = "E10_InsF102"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF102No = Trim$(txtF102No.Text)
   strF102Date = DateDMY2YMD(mskDate(CA_F102_DATE).Text)
   strBudgetYear = GetBudgetYear(mskDate(CA_F102_DATE).Text)
   strFlagRequest = EncodeFlagRequest
   strSectionName = Trim$(txtSectionName.Text)
   strSectionFrom = Trim$(txtSectionFrom.Text)
   strSectionTo = Trim$(txtSectionTo.Text)
   strRemark = Trim$(txtRemark.Text)
   strRequestName = Trim$(cboRequestName.Text)
   strRequestPos = Trim$(txtRequestPos.Text)
   strRequestDate = DateDMY2YMD(mskDate(CA_REQUEST_DATE).Text)
   strFlagApproval = EncodeFlagApproval
   strApprName = Trim$(cboApprName.Text)
   strApprPos = Trim$(txtApprPos.Text)
   strApprDate = DateDMY2YMD(mskDate(CA_APPR_DATE).Text)
   strPayApprName = Trim$(cboPayApprName.Text)
   strPayApprDate = DateDMY2YMD(mskDate(CA_PAY_APPR_DATE).Text)
   strAccountDate = DateDMY2YMD(mskDate(CA_ACCOUNT_DATE).Text)
   strAccountDesc = Trim$(cboAccountName.Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   strReceiveDetail = Trim$(txtReceiveDetail.Text)
   strReceiveName = Trim$(cboReceiveName.Text)
   strReceivePos = Trim$(txtReceivePos.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_DATE", strF102Date) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_REQUEST", strFlagRequest) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_NAME", strSectionName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_FROM", strSectionFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_TO", strSectionTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_NAME", strRequestName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_POS", strRequestPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_DATE", strRequestDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_APPROVAL", strFlagApproval) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_NAME", strApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_POS", strApprPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", strApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_NAME", strPayApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_DATE", strPayApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DATE", strAccountDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DESC", strAccountDesc) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DETAIL", strReceiveDetail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      strOfficeMatID = mCArray(i, GCOL.C_OFFICE_MAT_ID)
      strOrderNo = Format_Number(mCArray(i, GCOL.C_ORDER_NO), 0, False)
      strUnitID = mCArray(i, GCOL.C_UNIT_ID)
      strQuantity = UnFormat_Number(mCArray(i, GCOL.C_QUANTITY), 0)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "ORDER_NO", strOrderNo, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", strUnitID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strRowCount = Trim$(str(mCArray.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If lngRetCode = RET_DUPLICATE_DATA Then
         If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_F102_NO Then
            mLock.UnlockUI
            If txtF102No.Enabled And txtF102No.Visible Then
               txtF102No.SetFocus
            End If
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertF102")
   Err.Raise gErrhandler.LastErrNo, "InsertF102", gErrhandler.LastErrMsg
End Function

Private Function UpdateF102() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   
   Dim strServiceOption As String
   Dim strF102ID As String
   Dim strOrgID As String
   Dim strF102No As String
   Dim strF102Date As String
   Dim strBudgetYear As String
   Dim strFlagRequest As String
   Dim strSectionName As String
   Dim strSectionFrom As String
   Dim strSectionTo As String
   Dim strRemark As String
   Dim strRequestName As String
   Dim strRequestPos As String
   Dim strRequestDate As String
   Dim strFlagApproval As String
   Dim strApprName As String
   Dim strApprPos As String
   Dim strApprDate As String
   Dim strPayApprName As String
   Dim strPayApprDate As String
   Dim strAccountDate As String
   Dim strAccountDesc As String
   Dim strReceiveDate As String
   Dim strReceiveDetail As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   
   Dim strRowCount As String
   Dim strOfficeMatID As String
   Dim strOrderNo As String
   Dim strUnitID As String
   Dim strQuantity As String
   
   UpdateF102 = False
   
   strServiceName = "E10_UpdF102"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_C
   strF102ID = mF102ID
   strOrgID = gUser.ORG_ID
   strF102No = Trim$(txtF102No.Text)
   strF102Date = DateDMY2YMD(mskDate(CA_F102_DATE).Text)
   strBudgetYear = GetBudgetYear(mskDate(CA_F102_DATE).Text)
   strFlagRequest = EncodeFlagRequest
   strSectionName = Trim$(txtSectionName.Text)
   strSectionFrom = Trim$(txtSectionFrom.Text)
   strSectionTo = Trim$(txtSectionTo.Text)
   strRemark = Trim$(txtRemark.Text)
   strRequestName = Trim$(cboRequestName.Text)
   strRequestPos = Trim$(txtRequestPos.Text)
   strRequestDate = DateDMY2YMD(mskDate(CA_REQUEST_DATE).Text)
   strFlagApproval = EncodeFlagApproval
   strApprName = Trim$(cboApprName.Text)
   strApprPos = Trim$(txtApprPos.Text)
   strApprDate = DateDMY2YMD(mskDate(CA_APPR_DATE).Text)
   strPayApprName = Trim$(cboPayApprName.Text)
   strPayApprDate = DateDMY2YMD(mskDate(CA_PAY_APPR_DATE).Text)
   strAccountDate = DateDMY2YMD(mskDate(CA_ACCOUNT_DATE).Text)
   strAccountDesc = Trim$(cboAccountName.Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   strReceiveDetail = Trim$(txtReceiveDetail.Text)
   strReceiveName = Trim$(cboReceiveName.Text)
   strReceivePos = Trim$(txtReceivePos.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", strF102ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_DATE", strF102Date) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_REQUEST", strFlagRequest) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_NAME", strSectionName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_FROM", strSectionFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SECTION_TO", strSectionTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_NAME", strRequestName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_POS", strRequestPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQUEST_DATE", strRequestDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_APPROVAL", strFlagApproval) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_NAME", strApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_POS", strApprPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPR_DATE", strApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_NAME", strPayApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_DATE", strPayApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DATE", strAccountDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DESC", strAccountDesc) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DETAIL", strReceiveDetail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      strOfficeMatID = mCArray(i, GCOL.C_OFFICE_MAT_ID)
      strOrderNo = Format_Number(mCArray(i, GCOL.C_ORDER_NO), 0, False)
      strUnitID = mCArray(i, GCOL.C_UNIT_ID)
      strQuantity = UnFormat_Number(mCArray(i, GCOL.C_QUANTITY), 0)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "ORDER_NO", strOrderNo, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", strUnitID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strRowCount = Trim$(str(mCArray.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF102")
   Err.Raise gErrhandler.LastErrNo, "UpdateF102", gErrhandler.LastErrMsg
End Function

Private Function DeleteF102() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF102ID As String
   
   DeleteF102 = False
   
   strServiceName = "E10_DelF102"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF102ID = mF102ID
   
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", strF102ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF102")
   Err.Raise gErrhandler.LastErrNo, "DeleteF102", gErrhandler.LastErrMsg
End Function


Private Function CloseF102() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
  
   Dim strF102ID As String
   Dim strOrgID As String
   Dim strF102No As String
   Dim strF102Date As String
   Dim strFlagCancelRec As String
   Dim strCancelremark As String
   
   CloseF102 = False
   
   strServiceName = "E10_CloseF102"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

    If Not AccValidate_Lengh(txtCancelRemark.Text, Label2.Caption, 0, 250, False) Then
      mLock.UnlockUI
      If txtCancelRemark.Enabled And txtCancelRemark.Visible Then
         txtCancelRemark.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
            
   If mFlagPartialRec = FLAG_Y Then
         If chkCancel = Unchecked Then
               MsgBox "กรูณาคลิกเลือก" & chkCancel.Caption, vbExclamation, MSG_TITLE_EXCLAMATION
                mLock.UnlockUI
               GoTo BEFORE_EXIT
         End If
            
            strFlagCancelRec = "P"
   Else
          If chkCancelClose = Unchecked Then
               MsgBox "กรูณาคลิกเลือก" & chkCancelClose.Caption, vbExclamation, MSG_TITLE_EXCLAMATION
                mLock.UnlockUI
               GoTo BEFORE_EXIT
         End If
            
            strFlagCancelRec = "B"
   End If
          
   strF102ID = mF102ID
   strOrgID = gUser.ORG_ID
   strF102No = Trim$(txtF102No.Text)
   strF102Date = DateDMY2YMD(mskDate(CA_F102_DATE).Text)
   strCancelremark = Trim$(txtCancelRemark.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", strF102ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F102_DATE", strF102Date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CANCEL_RENARK", strCancelremark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_CANCEL_REC", strFlagCancelRec) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   CloseF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF102")
   Err.Raise gErrhandler.LastErrNo, "UpdateF102", gErrhandler.LastErrMsg
End Function

