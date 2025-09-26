VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS365 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS365.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยันการรับน้ำมัน"
      Height          =   300
      Left            =   150
      TabIndex        =   14
      Top             =   6600
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "การรับน้ำมันหล่อลื่นจากใบสั่งจ่ายน้ำมัน"
      Height          =   6495
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10440
         TabIndex        =   7
         Top             =   6600
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtUpdateDatetime 
         Height          =   315
         Left            =   9210
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   6060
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
      Begin EMS.SmartTextBox txtUpdateUser 
         Height          =   315
         Left            =   6450
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   6060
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
      Begin EMS.SmartTextBox txtCreateDatetime 
         Height          =   315
         Left            =   3330
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   6060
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   720
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   6060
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
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   495
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   11415
         Begin VB.CommandButton cmdF103 
            Caption         =   "..."
            Height          =   300
            Left            =   6735
            TabIndex        =   15
            Top             =   90
            Width           =   315
         End
         Begin EMS.SmartTextBox txtF103No 
            Height          =   315
            Left            =   4650
            TabIndex        =   16
            Top             =   90
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบสั่งจ่ายน้ำมัน"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   10
            Left            =   3090
            TabIndex        =   17
            Top             =   150
            Width           =   1410
         End
      End
      Begin VB.Frame fra1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5145
         Left            =   120
         TabIndex        =   12
         Top             =   810
         Width           =   11415
         Begin VB.Frame fraReceive 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดการรับ"
            Height          =   1935
            Left            =   5760
            TabIndex        =   33
            Top             =   3090
            Width           =   5475
            Begin EMS.SmartTextBox txtPetrolGradeCode 
               Height          =   315
               Left            =   1380
               TabIndex        =   34
               Top             =   360
               Width           =   1275
               _ExtentX        =   2249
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
            Begin EMS.SmartTextBox txtPetrolGradeDesc 
               Height          =   315
               Left            =   2700
               TabIndex        =   35
               Top             =   360
               Width           =   2505
               _ExtentX        =   4419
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
            Begin EMS.SmartTextBox txtReceivePrice 
               Height          =   315
               Left            =   3840
               TabIndex        =   36
               Top             =   1080
               Width           =   1365
               _ExtentX        =   2408
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtReceiveQTY 
               Height          =   315
               Left            =   1380
               TabIndex        =   37
               Top             =   1440
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtGradeUnitShortName 
               Height          =   315
               Left            =   1380
               TabIndex        =   38
               Top             =   1080
               Width           =   1095
               _ExtentX        =   1931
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
            Begin EMS.SmartTextBox txtGroup 
               Height          =   315
               Left            =   1380
               TabIndex        =   43
               Top             =   720
               Width           =   1275
               _ExtentX        =   2249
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
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "กลุ่มน้ำมัน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   11
               Left            =   585
               TabIndex        =   44
               Top             =   750
               Width           =   720
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   8
               Left            =   660
               TabIndex        =   42
               Top             =   1080
               Width           =   645
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสชนิดน้ำมัน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   2
               Left            =   270
               TabIndex        =   41
               Top             =   360
               Width           =   1035
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อหน่วย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   0
               Left            =   2760
               TabIndex        =   40
               Top             =   1080
               Width           =   960
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนรับ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   3
               Left            =   615
               TabIndex        =   39
               Top             =   1440
               Width           =   690
            End
         End
         Begin VB.Frame fraPay 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดการจ่าย"
            Height          =   1935
            Left            =   150
            TabIndex        =   18
            Top             =   3090
            Width           =   5490
            Begin EMS.SmartTextBox txt05 
               Height          =   315
               Left            =   2130
               TabIndex        =   19
               Top             =   2265
               Width           =   4215
               _ExtentX        =   7435
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtMakeCode 
               Height          =   315
               Left            =   1290
               TabIndex        =   20
               Top             =   360
               Width           =   735
               _ExtentX        =   1296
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
            Begin EMS.SmartTextBox txtPartCode 
               Height          =   315
               Left            =   1290
               TabIndex        =   21
               Top             =   720
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtPartName 
               Height          =   315
               Left            =   2550
               TabIndex        =   22
               Top             =   720
               Width           =   2595
               _ExtentX        =   4577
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
            Begin EMS.SmartTextBox txtPetrolUnitPrice 
               Height          =   315
               Left            =   3630
               TabIndex        =   23
               Top             =   1080
               Width           =   1515
               _ExtentX        =   2672
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtMakeName 
               Height          =   315
               Left            =   2070
               TabIndex        =   24
               Top             =   360
               Width           =   3075
               _ExtentX        =   5424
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
            Begin EMS.SmartTextBox txtUnitShortName 
               Height          =   315
               Left            =   1290
               TabIndex        =   25
               Top             =   1080
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtPetrolQuantity 
               Height          =   315
               Left            =   1290
               TabIndex        =   26
               Top             =   1440
               Width           =   1215
               _ExtentX        =   2143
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
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "ขนาด/ลักษณะ"
               ForeColor       =   &H000000FF&
               Height          =   195
               Index           =   4
               Left            =   960
               TabIndex        =   32
               Top             =   2325
               Width           =   990
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "ยี่ห้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   930
               TabIndex        =   31
               Top             =   360
               Width           =   300
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   5
               Left            =   270
               TabIndex        =   30
               Top             =   720
               Width           =   960
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   6
               Left            =   585
               TabIndex        =   29
               Top             =   1080
               Width           =   645
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อหน่วย"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   7
               Left            =   2610
               TabIndex        =   28
               Top             =   1080
               Width           =   960
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000009&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเบิก"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   9
               Left            =   450
               TabIndex        =   27
               Top             =   1440
               Width           =   780
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2895
            Left            =   120
            TabIndex        =   13
            Top             =   120
            Width           =   11145
            _ExtentX        =   19659
            _ExtentY        =   5106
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
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS365.frx":0005
            Column(2)       =   "frmEMSS365.frx":00CD
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS365.frx":0171
            FormatStyle(2)  =   "frmEMSS365.frx":0251
            FormatStyle(3)  =   "frmEMSS365.frx":03AD
            FormatStyle(4)  =   "frmEMSS365.frx":045D
            FormatStyle(5)  =   "frmEMSS365.frx":0511
            FormatStyle(6)  =   "frmEMSS365.frx":05E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS365.frx":06A1
         End
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   11
         Top             =   6060
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8130
         TabIndex        =   10
         Top             =   6060
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Index           =   0
         Left            =   2460
         TabIndex        =   9
         Top             =   6060
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   6060
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10560
      TabIndex        =   0
      Top             =   6600
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS365"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS365"
Private Const FORM_TITLE = "การรับน้ำมันหล่อลื่นจากใบสั่งจ่ายน้ำมัน"
Private Const SCREEN_ID = "EMSS365"

Private Const CONST_COL_COUNT = 21

Private Const CONST_MAKE_CODE = 0
Private Const CONST_MAKE_NAME = 1
Private Const CONST_PART_ID = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PART_UNIT_ID = 5
Private Const CONST_UNIT_SHORT_NAME = 6
Private Const CONST_PETROL_UNIT_PRICE = 7
Private Const CONST_PETROL_QUANTITY = 8
Private Const CONST_PETROL_GRADE_ID = 9
Private Const CONST_PETROL_GROUP_SHORT_NAME = 10
Private Const CONST_PETROL_GRADE_CODE = 11
Private Const CONST_PETROL_GRADE_DESC = 12
Private Const CONST_RECEIVE_PRICE = 13
Private Const CONST_RECEIVE_QTY = 14
Private Const CONST_GRADE_UNIT_ID = 15
Private Const CONST_GRADE_UNIT_SHORT_NAME = 16
Private Const CONST_PETROL_REQ_ID = 17
Private Const CONST_F103_NO = 18
Private Const CONST_INV_D_ID = 19
Private Const CONST_STATUS = 20

Private Const CONST_SERVICE_TYPE_A = "A"   'หน่วยบริการ
Private Const CONST_SERVICE_TYPE_B = "B"   'รถบริการ

Private Const CONST_PETROL_REQ_STATUS_C = "C"
Private Const CONST_PETROL_REQ_STATUS_R = "R"

Private mCArray As CGrdArray
Private mCGridEX As CGridEX

Private mServiceType As String
Private mLockStatusC As Boolean
Private mPetrolControlID As String
Private mInsertSuccess As Boolean
Private mStatus As String
Private mPetrolReqID As String
Private mDocNo As String
Private mCarID As String
Private mFromShowDetail As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let servicetype(sType As String)
   mServiceType = sType
End Property

Public Property Let LockStatusC(flag As Boolean)
   mLockStatusC = flag
End Property

Public Property Let PetrolControlID(ID As String)
   mPetrolControlID = ID
End Property

Public Property Get InsertSuccess() As Boolean
   InsertSuccess = mInsertSuccess
End Property

Public Property Let STATUS(s As String)
   mStatus = s
End Property

Public Property Let DocNo(DOC_NO As String)
   mDocNo = DOC_NO
End Property

Public Property Let CarID(ID As String)
   mCarID = ID
End Property

Public Property Let FromShowDetail(value As Boolean)
   mFromShowDetail = value
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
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
      
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me, True, True)
   
   Call initGrid
   
   If mDocNo <> "" Then
      txtF103No.Text = mDocNo
      If Not GetPetrolReqForRec Then
         GoTo BEFORE_EXIT
      End If
   Else
      cmdConfirm.Enabled = False
   End If
   
   If mStatus = CONST_PETROL_REQ_STATUS_C Then
      txtF103No.Enabled = True
      cmdF103.Enabled = True
   ElseIf mStatus = CONST_PETROL_REQ_STATUS_R Then
      txtF103No.Enabled = False
      cmdF103.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEX = Nothing

   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mStatus
      Case CONST_PETROL_REQ_STATUS_C
         If MsgBox(GetMsg(Confirmation, "ยืนยันการรับน้ำมันจากใบสั่งจ่ายน้ำมัน"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not InsertPetrolTransRecByPay Then
            GoTo BEFORE_EXIT
         End If
         
         mStatus = CONST_PETROL_REQ_STATUS_R
         Call SetLocalMode
         
      Case CONST_PETROL_REQ_STATUS_R
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการรับน้ำมันจากใบสั่งจ่ายน้ำมัน"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not DeletePetrolTransRecByPay Then
            GoTo BEFORE_EXIT
         End If
         
         Call ClearData
   End Select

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Call frmEMSS352.RefreshGrid
   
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

Private Sub cmdF103_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS364
   Set frm = New frmEMSS364
   frm.LockStatusC = True
   Select Case mServiceType
      Case CONST_SERVICE_TYPE_A
          frm.servicetype = CONST_SERVICE_TYPE_A
      Case CONST_SERVICE_TYPE_B
          frm.servicetype = CONST_SERVICE_TYPE_B
   End Select
   
   frm.CarID = mCarID
   frm.show vbModal
   
   If Not frm.GetFlagSelected Then
      GoTo BEFORE_EXIT
   End If
   
   txtF103No.Text = frm.GetF103No
   mStatus = "C"
   
   If Not GetPetrolReqForRec Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF103_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub txtF103No_Change()
On Error GoTo ErrHandle
   
   Call ClearData("txtF103No")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF103No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF103No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii <> vbKeyReturn Then
       GoTo BEFORE_EXIT
   End If
   
   If Not GetPetrolReqForRec Then
    GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF103No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Dim i As Integer
   i = grdData.row
   
   If i <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = mCArray(i, CONST_MAKE_CODE)
   txtMakeName.Text = mCArray(i, CONST_MAKE_NAME)
   txtPartCode.Text = mCArray(i, CONST_PART_CODE)
   txtPartName.Text = mCArray(i, CONST_PART_NAME)
   txtUnitShortName.Text = mCArray(i, CONST_UNIT_SHORT_NAME)
   txtPetrolUnitPrice.Text = mCArray(i, CONST_PETROL_UNIT_PRICE)
   txtPetrolQuantity.Text = mCArray(i, CONST_PETROL_QUANTITY)
   
   txtPetrolGradeCode.Text = mCArray(i, CONST_PETROL_GRADE_CODE)
   txtPetrolGradeDesc.Text = mCArray(i, CONST_PETROL_GRADE_DESC)
   txtGradeUnitShortName.Text = mCArray(i, CONST_GRADE_UNIT_SHORT_NAME)
   txtReceivePrice.Text = mCArray(i, CONST_RECEIVE_PRICE)
   txtReceiveQTY.Text = mCArray(i, CONST_RECEIVE_QTY)
   txtGroup.Text = mCArray(i, CONST_PETROL_GROUP_SHORT_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเบิก", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนรับ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GRADE_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GRADE_UNIT_SHORT_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F103_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INV_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function GetPetrolReqForRec() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim cls As clsPipeData

   GetPetrolReqForRec = False
   
   strServiceName = "E3_GetPetrolReqForRec"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   
   If Not SASDAddVar(gSASc, lngSin, "F103_NO", Trim$(txtF103No.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQ_TYPE", EncodeReqTypeByServiceType(mServiceType)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", mStatus) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CAR_ID", mCarID) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(CONST_MAKE_CODE, "MAKE_CODE")
   Call cls.SetValue(CONST_MAKE_NAME, "MAKE_NAME")
   Call cls.SetValue(CONST_PART_ID, "PART_ID")
   Call cls.SetValue(CONST_PART_CODE, "PART_CODE")
   Call cls.SetValue(CONST_PART_NAME, "PART_NAME")
   Call cls.SetValue(CONST_PART_UNIT_ID, "PART_UNIT_ID")
   Call cls.SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
   Call cls.SetValue(CONST_PETROL_UNIT_PRICE, "PETROL_UNIT_PRICE")
   Call cls.SetValue(CONST_PETROL_QUANTITY, "PETROL_QUANTITY")
   Call cls.SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")
   Call cls.SetValue(CONST_PETROL_GROUP_SHORT_NAME, "GROUP_SHORT_NAME")
   Call cls.SetValue(CONST_PETROL_GRADE_CODE, "PETROL_GRADE_CODE")
   Call cls.SetValue(CONST_PETROL_GRADE_DESC, "PETROL_GRADE_DESC")
   Call cls.SetValue(CONST_RECEIVE_PRICE, "RECEIVE_PRICE")
   Call cls.SetValue(CONST_RECEIVE_QTY, "RECEIVE_QTY")
   Call cls.SetValue(CONST_GRADE_UNIT_ID, "GRADE_UNIT_ID")
   Call cls.SetValue(CONST_GRADE_UNIT_SHORT_NAME, "GRADE_UNIT_SHORT_NAME")
   Call cls.SetValue(CONST_PETROL_REQ_ID, "PETROL_REQ_ID")
   Call cls.SetValue(CONST_F103_NO, "F103_NO")
   Call cls.SetValue(CONST_INV_D_ID, "INV_D_ID")
   Call cls.SetValue(CONST_STATUS, "STATUS")
   
   For i = 0 To lngRowCount - 1
      
      pData(CONST_MAKE_CODE) = cls.GetValue(CONST_MAKE_CODE)
      pData(CONST_MAKE_NAME) = cls.GetValue(CONST_MAKE_NAME)
      pData(CONST_PART_ID) = cls.GetValue(CONST_PART_ID)
      pData(CONST_PART_CODE) = cls.GetValue(CONST_PART_CODE)
      pData(CONST_PART_NAME) = cls.GetValue(CONST_PART_NAME)
      pData(CONST_PART_UNIT_ID) = cls.GetValue(CONST_PART_UNIT_ID)
      pData(CONST_UNIT_SHORT_NAME) = cls.GetValue(CONST_UNIT_SHORT_NAME)
      pData(CONST_PETROL_UNIT_PRICE) = Format_Number(cls.GetValue(CONST_PETROL_UNIT_PRICE))
      pData(CONST_PETROL_QUANTITY) = Format_Number(cls.GetValue(CONST_PETROL_QUANTITY), 0)
      pData(CONST_PETROL_GRADE_ID) = cls.GetValue(CONST_PETROL_GRADE_ID)
      pData(CONST_PETROL_GROUP_SHORT_NAME) = cls.GetValue(CONST_PETROL_GROUP_SHORT_NAME)
      pData(CONST_PETROL_GRADE_CODE) = cls.GetValue(CONST_PETROL_GRADE_CODE)
      pData(CONST_PETROL_GRADE_DESC) = cls.GetValue(CONST_PETROL_GRADE_DESC)
      pData(CONST_RECEIVE_PRICE) = Format_Number(cls.GetValue(CONST_RECEIVE_PRICE))
      pData(CONST_RECEIVE_QTY) = Format_Number(cls.GetValue(CONST_RECEIVE_QTY))
      pData(CONST_GRADE_UNIT_ID) = cls.GetValue(CONST_GRADE_UNIT_ID)
      pData(CONST_GRADE_UNIT_SHORT_NAME) = cls.GetValue(CONST_GRADE_UNIT_SHORT_NAME)
      pData(CONST_PETROL_REQ_ID) = cls.GetValue(CONST_PETROL_REQ_ID)
      mPetrolReqID = pData(CONST_PETROL_REQ_ID)
      pData(CONST_F103_NO) = cls.GetValue(CONST_F103_NO)
      pData(CONST_INV_D_ID) = cls.GetValue(CONST_INV_D_ID)
      pData(CONST_STATUS) = cls.GetValue(CONST_STATUS)
      mStatus = pData(CONST_STATUS)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridEX.Rebind
   
   txtCreateUser.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   Call SetLocalMode
   
   GetPetrolReqForRec = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolReqForRec")
   err.Raise gErrhandler.LastErrNo, "GetPetrolReqForRec", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolTransRecByPay() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim Rowcount As Long
   
   Dim pData() As String

   InsertPetrolTransRecByPay = False
   
   strServiceName = "E3_InsPetrolTransRecByPay"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   Rowcount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_ID", mCArray(i, CONST_PETROL_REQ_ID)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "F103_NO", mCArray(i, CONST_F103_NO)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "INV_D_ID", mCArray(i, CONST_INV_D_ID), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_UNIT_ID", mCArray(i, CONST_PART_UNIT_ID), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_UNIT_PRICE", Format_Number(mCArray(i, CONST_PETROL_UNIT_PRICE), 2, False), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_QUANTITY", Format_Number(mCArray(i, CONST_PETROL_QUANTITY), 2, False), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_GRADE_ID", mCArray(i, CONST_PETROL_GRADE_ID), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "GRADE_UNIT_ID", mCArray(i, CONST_GRADE_UNIT_ID), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "RECEIVE_PRICE", Format_Number(mCArray(i, CONST_RECEIVE_PRICE), 2, False), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "RECEIVE_QTY", Format_Number(mCArray(i, CONST_RECEIVE_QTY), 2, False), Rowcount) Then GoTo BEFORE_EXIT
      
         Rowcount = Rowcount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "RECORD_COUNT", Trim$(str(Rowcount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mInsertSuccess = True
   InsertPetrolTransRecByPay = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolTransRecByPay")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolTransRecByPay", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolTransRecByPay() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeletePetrolTransRecByPay = False
   
   strServiceName = "E3_DelPetrolTransRecByPay"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_ID", mPetrolReqID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolTransRecByPay = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolTransRecByPay")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolTransRecByPay", gErrhandler.LastErrMsg
End Function

Private Function EncodeReqTypeByServiceType(ByVal sType As String) As String
On Error GoTo ErrHandle
  
   Select Case sType
      Case CONST_SERVICE_TYPE_A
         'เบิกเข้าหน่วยบริการ
         EncodeReqTypeByServiceType = "L"
      Case CONST_SERVICE_TYPE_B
         'เบิกเข้ารถบริการฯ
         EncodeReqTypeByServiceType = "C"
   End Select
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReqType")
   err.Raise gErrhandler.LastErrNo, "EncodeReqType", gErrhandler.LastErrMsg
End Function

Private Sub ClearData(Optional ByVal exOption As String)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> exOption Then
            obj.Text = ""
         End If
      End If
   Next
   
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdConfirm.Enabled = False
   cmdConfirm.Caption = "ยืนยันการรับน้ำมัน"
   
   If Not mFromShowDetail Then
      mStatus = CONST_PETROL_REQ_STATUS_C
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Select Case mStatus
      Case CONST_PETROL_REQ_STATUS_C
         cmdConfirm.Caption = "ยืนยันการรับน้ำมัน"
         If mCArray.ItemCount > 0 Then
            cmdConfirm.Enabled = True
         Else
            cmdConfirm.Enabled = False
         End If
         
      Case CONST_PETROL_REQ_STATUS_R
         cmdConfirm.Caption = "ยกเลิกการรับน้ำมัน"
         If mCArray.ItemCount > 0 Then
            cmdConfirm.Enabled = True
         Else
            cmdConfirm.Enabled = False
         End If
         
      Case Else
         cmdConfirm.Caption = "ยืนยันการรับน้ำมัน"
         cmdConfirm.Enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub
