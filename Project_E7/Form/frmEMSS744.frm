VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS744 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS744.frx":0000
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
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00FFFFFF&
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9330
      TabIndex        =   76
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยืนยันการรับคืน"
      Height          =   300
      Index           =   0
      Left            =   180
      TabIndex        =   69
      Top             =   6600
      Width           =   1800
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   45
      TabIndex        =   3
      Top             =   0
      Width           =   11655
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   1800
         Width           =   6435
         _ExtentX        =   11351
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
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9210
         TabIndex        =   6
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6450
         TabIndex        =   7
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3330
         TabIndex        =   8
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   720
         TabIndex        =   9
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
         Height          =   1515
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   9405
            Style           =   1  'Graphical
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5520
            Style           =   1  'Graphical
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   2805
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1200
            TabIndex        =   21
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtFromSection 
            Height          =   315
            Left            =   1200
            TabIndex        =   22
            Top             =   600
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1200
            TabIndex        =   23
            Top             =   975
            Width           =   5220
            _ExtentX        =   9208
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4365
            TabIndex        =   26
            Top             =   247
            Width           =   1140
            _ExtentX        =   2011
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
            Index           =   1
            Left            =   8250
            TabIndex        =   28
            Top             =   240
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtToSection 
            Height          =   315
            Left            =   4365
            TabIndex        =   29
            Top             =   600
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtF601No 
            Height          =   315
            Left            =   8250
            TabIndex        =   44
            Top             =   600
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtMachineNo 
            Height          =   315
            Left            =   8250
            TabIndex        =   75
            Top             =   975
            Width           =   1485
            _ExtentX        =   2619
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
         Begin VB.Label lblMachineNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล "
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   6600
            TabIndex        =   68
            Top             =   975
            Width           =   1575
         End
         Begin VB.Label lblF601No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "พ.6-01 เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7305
            TabIndex        =   45
            Top             =   600
            Width           =   870
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   420
            TabIndex        =   20
            Top             =   975
            Width           =   675
         End
         Begin VB.Label lblToSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4065
            TabIndex        =   19
            Top             =   600
            Width           =   180
         End
         Begin VB.Label lblFromSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            Height          =   195
            Left            =   825
            TabIndex        =   18
            Top             =   600
            Width           =   270
         End
         Begin VB.Label lblReturnDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับคืน"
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
            Left            =   7440
            TabIndex        =   17
            Top             =   270
            Width           =   735
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3405
            TabIndex        =   16
            Top             =   270
            Width           =   840
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   0
            TabIndex        =   15
            Top             =   270
            Width           =   1095
         End
      End
      Begin VB.Frame fra2 
         BackColor       =   &H00E8EFE0&
         Height          =   3855
         Left            =   120
         TabIndex        =   50
         Top             =   2160
         Width           =   11415
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้รับ"
            ForeColor       =   &H00FF0000&
            Height          =   1455
            Left            =   5760
            TabIndex        =   58
            Top             =   1530
            Width           =   5400
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   4890
               Style           =   1  'Graphical
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtReceivePosition 
               Height          =   315
               Left            =   880
               TabIndex        =   60
               Top             =   840
               Width           =   2200
               _ExtentX        =   3889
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
               Left            =   3780
               TabIndex        =   61
               Top             =   360
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReceiveName 
               Height          =   315
               Left            =   180
               TabIndex        =   74
               Top             =   330
               Width           =   2900
               _ExtentX        =   5106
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
            Begin VB.Label lblSignReceiveDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Left            =   3225
               TabIndex        =   63
               Top             =   390
               Width           =   480
            End
            Begin VB.Label lblReceivePosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   240
               TabIndex        =   62
               Top             =   840
               Width           =   600
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   8910
            Style           =   1  'Graphical
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   630
            Width           =   315
         End
         Begin VB.Frame Frame10 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้จัดส่ง"
            ForeColor       =   &H00000000&
            Height          =   1455
            Left            =   240
            TabIndex        =   51
            Top             =   1530
            Width           =   5400
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   4920
               Style           =   1  'Graphical
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtSendPosition 
               Height          =   315
               Left            =   875
               TabIndex        =   53
               Top             =   840
               Width           =   2200
               _ExtentX        =   3889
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
               Left            =   3810
               TabIndex        =   54
               Top             =   360
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboSendName 
               Height          =   315
               Left            =   180
               TabIndex        =   73
               Top             =   330
               Width           =   2895
               _ExtentX        =   5106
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
            Begin VB.Label lblSendPosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   240
               TabIndex        =   56
               Top             =   840
               Width           =   600
            End
            Begin VB.Label lblSignSendDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Left            =   3255
               TabIndex        =   55
               Top             =   390
               Width           =   480
            End
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   7620
            TabIndex        =   64
            Top             =   630
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSendBy 
            Height          =   315
            Left            =   1200
            TabIndex        =   65
            Top             =   630
            Width           =   5415
            _ExtentX        =   9551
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
         Begin VB.Label lblSendBy 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ส่งไปโดย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   67
            Top             =   630
            Width           =   645
         End
         Begin VB.Label lblSendDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7260
            TabIndex        =   66
            Top             =   660
            Width           =   315
         End
      End
      Begin VB.Frame fra1 
         BackColor       =   &H00E8EFE0&
         Height          =   3855
         Left            =   120
         TabIndex        =   10
         Top             =   2160
         Width           =   11415
         Begin GridEX20.GridEX grdData 
            Height          =   2055
            Left            =   120
            TabIndex        =   30
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   3625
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
            Column(1)       =   "frmEMSS744.frx":0005
            Column(2)       =   "frmEMSS744.frx":00CD
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS744.frx":0171
            FormatStyle(2)  =   "frmEMSS744.frx":0251
            FormatStyle(3)  =   "frmEMSS744.frx":03AD
            FormatStyle(4)  =   "frmEMSS744.frx":045D
            FormatStyle(5)  =   "frmEMSS744.frx":0511
            FormatStyle(6)  =   "frmEMSS744.frx":05E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS744.frx":06A1
         End
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1200
            TabIndex        =   36
            Top             =   2310
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   1200
            TabIndex        =   37
            Top             =   2670
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUnit 
            Height          =   315
            Left            =   1200
            TabIndex        =   38
            Top             =   3030
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUnitPrice 
            Height          =   315
            Left            =   4200
            TabIndex        =   39
            Top             =   3030
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtPartTypeCode 
            Height          =   315
            Left            =   6240
            TabIndex        =   40
            Top             =   2310
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   2490
            TabIndex        =   41
            Top             =   2310
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   2490
            TabIndex        =   42
            Top             =   2670
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtPartTypeName 
            Height          =   315
            Left            =   7290
            TabIndex        =   43
            Top             =   2310
            Width           =   2535
            _ExtentX        =   4471
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   6225
            TabIndex        =   46
            Top             =   3030
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtTotalPrice 
            Height          =   315
            Left            =   8130
            TabIndex        =   48
            Top             =   3030
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtFillIn 
            Height          =   315
            Left            =   1200
            TabIndex        =   70
            Top             =   3390
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblFillIn 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บรรจุใน"
            Height          =   195
            Left            =   510
            TabIndex        =   71
            Top             =   3390
            Width           =   585
         End
         Begin VB.Label lblTotalPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคารวม"
            Height          =   195
            Left            =   7425
            TabIndex        =   49
            Top             =   3060
            Width           =   630
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            Height          =   195
            Left            =   5655
            TabIndex        =   47
            Top             =   3060
            Width           =   495
         End
         Begin VB.Label lblPartType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            Height          =   195
            Left            =   5040
            TabIndex        =   35
            Top             =   2340
            Width           =   1155
         End
         Begin VB.Label lblUnitPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อหน่วย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3135
            TabIndex        =   34
            Top             =   3060
            Width           =   960
         End
         Begin VB.Label lblUnit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   195
            Left            =   450
            TabIndex        =   33
            Top             =   3030
            Width           =   645
         End
         Begin VB.Label lblPart 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            Height          =   195
            Left            =   135
            TabIndex        =   32
            Top             =   2670
            Width           =   960
         End
         Begin VB.Label lblMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            Height          =   195
            Left            =   510
            TabIndex        =   31
            Top             =   2310
            Width           =   585
         End
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7140
         TabIndex        =   72
         Top             =   1830
         Width           =   555
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   14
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
         TabIndex        =   13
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
         TabIndex        =   12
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
         TabIndex        =   11
         Top             =   6060
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   0
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4680
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   2
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   77
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยกเลิกการรับคืน"
      Height          =   300
      Index           =   1
      Left            =   180
      TabIndex        =   78
      Top             =   6600
      Width           =   1800
   End
End
Attribute VB_Name = "frmEMSS744"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS744"
Private Const FORM_TITLE = "การรับ Component เข้าคลังพัสดุ"
Private Const SCREEN_ID = "EMSS744"

Private Const CONST_COL_COUNT = 13

Private Const CONST_SEQUENCE = 0
Private Const CONST_PART_ID = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_MAKE_CODE = 4
Private Const CONST_MAKE_NAME = 5
Private Const CONST_PART_TYPE_CODE = 6
Private Const CONST_PART_TYPE_NAME = 7
Private Const CONST_QUANTITY = 8
Private Const CONST_UNIT_SHORT_NAME = 9
Private Const CONST_UNIT_PRICE = 10
Private Const CONST_TOTAL_PRICE = 11
Private Const CONST_FILL_IN = 12

Private Const CONST_REPAIR_REQ_ID = 0
Private Const CONST_F601_NO = 1
Private Const CONST_F601_DATE = 2
Private Const CONST_DOH_NO = 3

Private Const CONST_STATUS_O = "O"          'จัดทำเอกสาร
Private Const CONST_STATUS_S = "S"           'ส่งคลังพัสดุ
Private Const CONST_STATUS_C = "C"           'รับแล้ว

Private Const CONST_SERVICE_OPTION_RETURN = "R"
Private Const CONST_SERVICE_OPTION_CANCEL = "C"


Private Const CONST_REPAIR_REQ_TYPE_COMPONENT = "C"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mPartReturnID As String
Private mPartID As String
Private mRepairReqID As String
Private mServiceOption As String
Private mDocSTATUS As String
Private mFlagProcessByUser As Boolean
Private mF601Date As String
Private mFlagDocNoOK As Boolean
Private mTmpDocNo As String
Private mDocNo As String
Private mFlagFrom753 As Boolean

'###############################################
'##                                              Property                                                   ##
'###############################################

Public Property Let DocNo(value As String)
   mDocNo = value
End Property

Public Property Let FlagFrom753(value As Boolean)
   mFlagFrom753 = value
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
   Call Refresh_Tab_Control(Me)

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
    
    Me.tag = SCREEN_ID & "-" & gCurrBudgetType
    cmdUpdateDoc(0).tag = "APPROVE"
    cmdUpdateDoc(1).tag = "CANCEL-APPROVE"
    cmdSearch.tag = "SEARCH"
    cmdDocNo.tag = "SEARCH"
    cmdPrint.tag = "PRINT"
    Call InitForm_Style(Me)

   Call InitGrid
   Call SetInitControlProperty
   Call SetTabIndex
   Call InitData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set frmEMSS744 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MySeachClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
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

   Call MySeachClick
   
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
   
   Dim Errcode As Long
   Dim clsReport As clsReport
   
   Set clsReport = New clsRptEMSF308
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mPartReturnID, "PART_RETURN_ID")
   
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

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

Private Sub cmdUpdateDoc_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mDocSTATUS
      Case CONST_STATUS_S
         mMainMode = Edit
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
      Case CONST_STATUS_C
         If Not ValidateMainData Then
            GoTo BEFORE_EXIT
         End If
         
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการรับคืน "), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         mServiceOption = CONST_SERVICE_OPTION_CANCEL
         
         If Not ApproveReturn Then
            GoTo BEFORE_EXIT
         End If
         
         If Not GetReturn Then
            GoTo BEFORE_EXIT
         End If
         
         mMainMode = Ready
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
      Case Else
         GoTo BEFORE_EXIT
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateDoc_Click")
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
   
   mServiceOption = CONST_SERVICE_OPTION_RETURN
   
   If Not ApproveReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetReturn Then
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

   Call ClearMainData(txtDocNo.name)
   If Not GetReturn Then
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
   If mFlagFrom753 Then
      frmEMSS753.RefreshData
   End If
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   Me.enabled = True
   If mskDate(Index).enabled Then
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub SmartTab1_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
        Case 0
            fra1.Visible = True
            fra2.Visible = False
        Case 1
            fra1.Visible = False
            fra2.Visible = True
    End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   Err.Raise gErrhandler.LastErrNo, "SmartTab1_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Ready And mMainMode <> Initial Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData("txtDocNo")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or (mMainMode <> Ready And mMainMode <> Initial) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เอกสารเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtDocNo.enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mPartReturnID = ""
   If Not GetReturn Then
      Me.enabled = True
      If txtDocNo.enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_Change()
On Error GoTo ErrHandle

   If Not mFlagProcessByUser Then
      GoTo BEFORE_EXIT
   End If

   txtQuantity.Text = Format_Number(txtQuantity.Text, 0, False)
   If Len(Trim$(txtQuantity.Text)) = 1 Then
      txtQuantity.SelStart = 1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = mCArray.data(grdData.row, CONST_MAKE_CODE)
   txtMakeName.Text = mCArray.data(grdData.row, CONST_MAKE_NAME)
   txtPartTypeCode.Text = mCArray.data(grdData.row, CONST_PART_TYPE_CODE)
   txtPartTypeName.Text = mCArray.data(grdData.row, CONST_PART_TYPE_NAME)
   txtPartCode.Text = mCArray.data(grdData.row, CONST_PART_CODE)
   txtPartName.Text = mCArray.data(grdData.row, CONST_PART_NAME)
   txtUnit.Text = mCArray.data(grdData.row, CONST_UNIT_SHORT_NAME)
   txtUnitPrice.Text = mCArray.data(grdData.row, CONST_UNIT_PRICE)
   txtQuantity.Text = mCArray.data(grdData.row, CONST_QUANTITY)
   txtTotalPrice.Text = mCArray.data(grdData.row, CONST_TOTAL_PRICE)
   txtFillIn.Text = mCArray.data(grdData.row, CONST_FILL_IN)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitPrice_Change()
On Error GoTo ErrHandle

   If txtUnitPrice.Text = "" Then
      GoTo BEFORE_EXIT
   End If
   
   txtTotalPrice.Text = str(CDbl(txtUnitPrice.Text) * val(txtQuantity.Text))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSendName_Change()
   txtSendPosition.Text = cboSendName.Text2
End Sub

Private Sub cboSendName_Click()
   txtSendPosition.Text = cboSendName.Text2
End Sub

Private Sub cboReceiveName_Change()
   txtReceivePosition.Text = cboReceiveName.Text2
End Sub

Private Sub cboReceiveName_Click()
   txtReceivePosition.Text = cboReceiveName.Text2
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
    
   SmartTab1.AddMenu ("รายการอะไหล่")
   SmartTab1.AddMenu ("ข้อมูลการลงนาม")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   cboSendName.Clone = gCboOfficer
   cboReceiveName.Clone = gCboOfficer
   
   cboSendName.LockLevel = cbsOffice
   cboReceiveName.LockLevel = cbsOffice
   
   If Len(mDocNo) <> 0 Then
      txtDocNo.Text = mDocNo
      If Not GetReturn Then
         GoTo BEFORE_EXIT
      End If
      mMainMode = Ready
   Else
      mMainMode = Initial
   End If
   
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTab Then
         obj.TabStop = False
      ElseIf Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
         obj.TabStop = True
      End If
   Next
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   cmdDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtFromSection.TabIndex = Index
   Index = Index + 1
   txtToSection.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtUnitPrice.TabIndex = Index
   Index = Index + 1
   txtFillIn.TabIndex = Index
   Index = Index + 1
   txtSendBy.TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   cboSendName.TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   txtSendPosition.TabIndex = Index
   Index = Index + 1
   cboReceiveName.TabIndex = Index
   Index = Index + 1
   mskDate(4).TabIndex = Index
   Index = Index + 1
   cmdDate(4).TabIndex = Index
   Index = Index + 1
   txtReceivePosition.TabIndex = Index
   Index = Index + 1
   cmdUpdateDoc(0).TabIndex = Index
   Index = Index + 1
   cmdUpdateDoc(1).TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDocNo.MaxLength = 20
   txtFromSection.MaxLength = 100
   txtToSection.MaxLength = 100
   txtRemark.MaxLength = 250
   
   txtUnitPrice.Alignment = vbRightJustify
   txtUnitPrice.InputStyle = eCurrency
   txtUnitPrice.MaxValue = 100000000000000#
   txtFillIn.MaxLength = 50
   
   txtSendBy.MaxLength = 100
   txtSendPosition.MaxLength = 100
   txtReceivePosition.MaxLength = 100

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub MySeachClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS745
   
   Set frm = New frmEMSS745
   frm.show vbModal, Me
   
   If Not frm.GetConfirm Then
      GoTo BEFORE_EXIT
   End If

   mPartReturnID = frm.GetPartReturnID
   If Not GetReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set frm = Nothing
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บรรจุใน", 2, jgexAlignCenter)
   
   m_TotalWidth = 23

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   Err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   'MainMode
   Select Case mMainMode
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.enabled = cBoolTag(obj.tag)
            End If
         Next
            
         txtDocNo.enabled = True
         cmdUpdateDoc(0).Visible = False
         cmdUpdateDoc(1).Visible = False
         
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.enabled = True
         
         Select Case mDocSTATUS
            Case CONST_STATUS_S
               cmdUpdateDoc(0).Visible = True
               cmdUpdateDoc(1).Visible = False
               cmdUpdateDoc(0).enabled = cBoolTag(cmdUpdateDoc(0).tag)
               
            Case CONST_STATUS_C
               cmdUpdateDoc(0).Visible = False
               cmdUpdateDoc(1).Visible = True
               cmdUpdateDoc(1).enabled = cBoolTag(cmdUpdateDoc(1).tag)
               
            Case Else
               cmdUpdateDoc(0).Visible = True
               cmdUpdateDoc(1).Visible = False
               cmdUpdateDoc(0).enabled = False
               
         End Select
         
      Case Edit
         cmdUpdateDoc(0).enabled = False
         SmartTab1.Selected(1) = True
         
         mskDate(1).enabled = True
         cmdDate(1).enabled = True
         
         cboReceiveName.enabled = True
         txtReceivePosition.enabled = True
         mskDate(4).enabled = True
         cmdDate(4).enabled = True
         
         Me.enabled = True
         If mskDate(1).enabled Then
            mskDate(1).SetFocus
         End If
      
   End Select
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim clsValidateOfficer As clsValidateCboOfficer
   Set clsValidateOfficer = New clsValidateCboOfficer
   
   ValidateMainData = False
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่รับคืน", True) Then
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(cboReceiveName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If cboReceiveName.enabled Then
         SmartTab1.Selected(1) = True
         cboReceiveName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtReceivePosition.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtReceivePosition.enabled Then
         SmartTab1.Selected(1) = True
         txtReceivePosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(4), "วันที่ลงนามผู้รับ", True, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   'Validate Combo Officer
   Call clsValidateOfficer.AddCombo(cboReceiveName)
   If Not clsValidateOfficer.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True, Optional ByVal smartTabIndex As Integer) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name) Then
      Me.enabled = True
      If smartTabIndex >= 0 Then SmartTab1.Selected(smartTabIndex) = True
      If obj.enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   Err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function

Private Sub ClearMainData(Optional ByVal exOption As String)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> exOption Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   mRepairReqID = ""
   lblStatus.Caption = "สถานะ -"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   Err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Function GetReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmpRecord As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   GetReturn = False
   
   strServiceName = "E7_GetReturn"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_C) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
   mPartReturnID = SASDGetValue(gSASc, lngSout, "PART_RET_ID")
   txtDocNo.Text = SASDGetValue(gSASc, lngSout, "DOC_NO")
   mskDate(0).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))

   If SASDGetValue(gSASc, lngSout, "REC_DATE") <> "" Then
      mskDate(1).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "REC_DATE"))
   End If

   txtFromSection.Text = SASDGetValue(gSASc, lngSout, "FROM_SECTION")
   txtToSection.Text = SASDGetValue(gSASc, lngSout, "TO_SECTION")
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
   txtSendBy.Text = SASDGetValue(gSASc, lngSout, "SEND_BY")
   If SASDGetValue(gSASc, lngSout, "SEND_DATE") <> "" Then
      mskDate(2).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SEND_DATE"))
   End If
   cboSendName.TextStamp (SASDGetValue(gSASc, lngSout, "SEND_NAME"))
   txtSendPosition.Text = SASDGetValue(gSASc, lngSout, "SEND_POSITION")
   If SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE") <> "" Then
      mskDate(3).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE"))
   End If
   cboReceiveName.TextStamp (SASDGetValue(gSASc, lngSout, "RECEIVE_NAME"))
   txtReceivePosition.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   If SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE") <> "" Then
      mskDate(4).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE"))
   End If
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "STATUS")
   lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)

   txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))

   'Data Detail
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean

   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i

   aString(CONST_SEQUENCE) = ""
   aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(CONST_PART_TYPE_CODE) = SASDGetValue(gSASc, lngSout, "PART_TYPE_CODE")
   aString(CONST_PART_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "PART_TYPE_NAME")
   aString(CONST_QUANTITY) = SASDGetValue(gSASc, lngSout, "QUANTITY")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_UNIT_PRICE) = SASDGetValue(gSASc, lngSout, "PRICE")
   aString(CONST_TOTAL_PRICE) = ""
   aString(CONST_FILL_IN) = SASDGetValue(gSASc, lngSout, "FILL_IN")
   
   mCArray.Clear

   For i = 0 To lngRowCount - 1

      pData(CONST_SEQUENCE) = str(i + 1)
      pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
      pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
      pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
      pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
      pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))
      pData(CONST_PART_TYPE_CODE) = GetParam(aString(CONST_PART_TYPE_CODE), aStart(CONST_PART_TYPE_CODE), aEof(CONST_PART_TYPE_CODE))
      pData(CONST_PART_TYPE_NAME) = GetParam(aString(CONST_PART_TYPE_NAME), aStart(CONST_PART_TYPE_NAME), aEof(CONST_PART_TYPE_NAME))
      pData(CONST_QUANTITY) = Format_Number(GetParam(aString(CONST_QUANTITY), aStart(CONST_QUANTITY), aEof(CONST_QUANTITY)), 0)
      pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
      pData(CONST_UNIT_PRICE) = Format_Number(GetParam(aString(CONST_UNIT_PRICE), aStart(CONST_UNIT_PRICE), aEof(CONST_UNIT_PRICE)))
      If pData(CONST_UNIT_PRICE) <> "" And pData(CONST_QUANTITY) <> "" Then
         pData(CONST_TOTAL_PRICE) = Format_Number(str(CDbl(pData(CONST_UNIT_PRICE)) * val(pData(CONST_QUANTITY))))
      Else
         pData(CONST_TOTAL_PRICE) = "0.00"
      End If
      pData(CONST_FILL_IN) = GetParam(aString(CONST_FILL_IN), aStart(CONST_FILL_IN), aEof(CONST_FILL_IN))
      

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx.Rebind
   
   'Relate Detail [E7_REPAIR_REQ]
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT_2"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT_2"))
   ReDim aStart(lngRowCount - 1) As Long
   ReDim aEof(lngRowCount - 1) As Boolean
   
   For i = 0 To lngRowCount - 1
      aStart(i) = 1
   Next i
   
   For i = 0 To lngRowCount - 1
      
      strTmpRecord = SASDGetValue_Array(gSASc, lngSout, "RECORD_2", i)
      
      For j = 0 To lngColCount - 1
         Select Case j
            Case CONST_REPAIR_REQ_ID
               mRepairReqID = GetParam(strTmpRecord, aStart(i), aEof(i))
            
            Case CONST_F601_NO
               txtF601No.Text = GetParam(strTmpRecord, aStart(i), aEof(i))
            
            Case CONST_F601_DATE
               mF601Date = UserDateToThai(GetParam(strTmpRecord, aStart(i), aEof(i)))
            
            Case CONST_DOH_NO
               txtMachineNo.Text = Format_Machine(GetParam(strTmpRecord, aStart(i), aEof(i)))
            
         End Select
      Next j
   Next i
   
   mFlagDocNoOK = True
   mTmpDocNo = Trim$(txtDocNo.Text)
   
   GetReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetReturn")
   Err.Raise gErrhandler.LastErrNo, "GetReturn", gErrhandler.LastErrMsg
End Function

Private Function ApproveReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   ApproveReturn = False
   
   strServiceName = "E7_ApproveReturn"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SIGN_RECEIVE_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ApproveReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveReturn")
   Err.Raise gErrhandler.LastErrNo, "ApproveReturn", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String)
On Error GoTo ErrHandle

   Select Case Status
      Case CONST_STATUS_O
         DecodeDocStatus = "จัดทำเอกสาร"
         
      Case CONST_STATUS_S
         DecodeDocStatus = "ส่งคลังพัสดุ"
         
      Case CONST_STATUS_C
         DecodeDocStatus = "รับแล้ว"
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
