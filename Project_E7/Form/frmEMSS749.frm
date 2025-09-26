VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS749 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS749.frx":0000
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
      TabIndex        =   70
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยืนยันการรับคืน"
      Height          =   300
      Index           =   0
      Left            =   180
      TabIndex        =   64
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
         Top             =   1590
         Width           =   5685
         _ExtentX        =   10028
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
         Height          =   1305
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   300
            Index           =   1
            Left            =   9600
            Style           =   1  'Graphical
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6030
            Style           =   1  'Graphical
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3045
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1440
            TabIndex        =   21
            Top             =   120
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
            Left            =   1440
            TabIndex        =   22
            Top             =   480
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
            Left            =   1440
            TabIndex        =   23
            Top             =   840
            Width           =   9780
            _ExtentX        =   17251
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
            Left            =   4860
            TabIndex        =   26
            Top             =   120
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
            Left            =   8430
            TabIndex        =   28
            Top             =   120
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtToSection 
            Height          =   315
            Left            =   4860
            TabIndex        =   29
            Top             =   480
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
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   660
            TabIndex        =   20
            Top             =   870
            Width           =   675
         End
         Begin VB.Label lblToSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4575
            TabIndex        =   19
            Top             =   510
            Width           =   180
         End
         Begin VB.Label lblFromSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            Height          =   195
            Left            =   1065
            TabIndex        =   18
            Top             =   510
            Width           =   270
         End
         Begin VB.Label lblRecDate 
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
            Left            =   7590
            TabIndex        =   17
            Top             =   150
            Width           =   735
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3915
            TabIndex        =   16
            Top             =   150
            Width           =   840
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   450
            TabIndex        =   15
            Top             =   150
            Width           =   885
         End
      End
      Begin VB.Frame fra2 
         BackColor       =   &H00E8EFE0&
         Height          =   4035
         Left            =   120
         TabIndex        =   47
         Top             =   1980
         Width           =   11415
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้รับ"
            ForeColor       =   &H00FF0000&
            Height          =   1455
            Left            =   5760
            TabIndex        =   55
            Top             =   1560
            Width           =   5400
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   4950
               Style           =   1  'Graphical
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtReceivePosition 
               Height          =   315
               Left            =   850
               TabIndex        =   57
               Top             =   810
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
               Left            =   3840
               TabIndex        =   58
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
               Left            =   150
               TabIndex        =   68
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
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Index           =   1
               Left            =   3285
               TabIndex        =   60
               Top             =   390
               Width           =   480
            End
            Begin VB.Label lblReceivePosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   210
               TabIndex        =   59
               Top             =   840
               Width           =   600
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   8910
            Style           =   1  'Graphical
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   600
            Width           =   315
         End
         Begin VB.Frame Frame10 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้จัดส่ง"
            ForeColor       =   &H00000000&
            Height          =   1455
            Left            =   210
            TabIndex        =   48
            Top             =   1560
            Width           =   5400
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   4950
               Style           =   1  'Graphical
               TabIndex        =   49
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtSendPosition 
               Height          =   315
               Left            =   820
               TabIndex        =   50
               Top             =   810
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
               Left            =   3840
               TabIndex        =   51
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
               Left            =   120
               TabIndex        =   67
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
            Begin VB.Label lblSendPosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   180
               TabIndex        =   53
               Top             =   840
               Width           =   600
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Index           =   2
               Left            =   3315
               TabIndex        =   52
               Top             =   390
               Width           =   480
            End
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   7620
            TabIndex        =   61
            Top             =   600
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
            TabIndex        =   62
            Top             =   600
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
            TabIndex        =   46
            Top             =   600
            Width           =   645
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   7260
            TabIndex        =   63
            Top             =   630
            Width           =   315
         End
      End
      Begin VB.Frame fra1 
         BackColor       =   &H00E8EFE0&
         Height          =   4035
         Left            =   120
         TabIndex        =   10
         Top             =   1980
         Width           =   11415
         Begin GridEX20.GridEX grdData 
            Height          =   2385
            Left            =   120
            TabIndex        =   30
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   4207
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
            Column(1)       =   "frmEMSS749.frx":0005
            Column(2)       =   "frmEMSS749.frx":00CD
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS749.frx":0171
            FormatStyle(2)  =   "frmEMSS749.frx":0251
            FormatStyle(3)  =   "frmEMSS749.frx":03AD
            FormatStyle(4)  =   "frmEMSS749.frx":045D
            FormatStyle(5)  =   "frmEMSS749.frx":0511
            FormatStyle(6)  =   "frmEMSS749.frx":05E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS749.frx":06A1
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   1305
            Left            =   120
            TabIndex        =   31
            Top             =   2640
            Width           =   11175
            Begin EMS.SmartTextBox txtMakeCode 
               Height          =   315
               Left            =   1350
               TabIndex        =   32
               Top             =   120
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
               Left            =   1350
               TabIndex        =   33
               Top             =   480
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
            Begin EMS.SmartTextBox txtReturnUnitName 
               Height          =   315
               Left            =   8010
               TabIndex        =   34
               Top             =   480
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
            Begin EMS.SmartTextBox txtReturnPrice 
               Height          =   315
               Left            =   1350
               TabIndex        =   35
               Top             =   840
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtReturnQuantity 
               Height          =   315
               Left            =   3630
               TabIndex        =   36
               Top             =   840
               Width           =   855
               _ExtentX        =   1508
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
            Begin EMS.SmartTextBox txtMakeName 
               Height          =   315
               Left            =   2610
               TabIndex        =   37
               Top             =   120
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
            Begin EMS.SmartTextBox txtPartName 
               Height          =   315
               Left            =   2610
               TabIndex        =   38
               Top             =   480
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
            Begin EMS.SmartTextBox txtReturnTotalPrice 
               Height          =   315
               Left            =   5430
               TabIndex        =   44
               Top             =   840
               Width           =   1455
               _ExtentX        =   2566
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
            Begin EMS.SmartTextBox txtFillIn 
               Height          =   315
               Left            =   8010
               TabIndex        =   65
               Top             =   840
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
            Begin VB.Label lblFillIn 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บรรจุใน"
               Height          =   195
               Left            =   7320
               TabIndex        =   66
               Top             =   840
               Width           =   585
            End
            Begin VB.Label lblReturnToltalPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ราคารวม"
               Height          =   195
               Left            =   4695
               TabIndex        =   45
               Top             =   870
               Width           =   630
            End
            Begin VB.Label lblReturnMake 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสยี่ห้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   660
               TabIndex        =   43
               Top             =   120
               Width           =   585
            End
            Begin VB.Label lbReturnlPart 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   285
               TabIndex        =   42
               Top             =   480
               Width           =   960
            End
            Begin VB.Label lblReturnUnitName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               Height          =   195
               Left            =   7260
               TabIndex        =   41
               Top             =   480
               Width           =   645
            End
            Begin VB.Label lblReturnPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อหน่วย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   285
               TabIndex        =   40
               Top             =   870
               Width           =   960
            End
            Begin VB.Label lblReturnQuantity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่คืน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2700
               TabIndex        =   39
               Top             =   870
               Width           =   825
            End
         End
      End
      Begin VB.Label lblDocStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7920
         TabIndex        =   69
         Top             =   1650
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
      TabIndex        =   71
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยกเลิกการรับคืน"
      Height          =   300
      Index           =   1
      Left            =   180
      TabIndex        =   72
      Top             =   6600
      Width           =   1800
   End
End
Attribute VB_Name = "frmEMSS749"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS749"
Private Const FORM_TITLE = "รับคืนน้ำมัน"
Private Const SCREEN_ID = "EMSS749"

Private Const CONST_COL_COUNT = 23

Private Const CONST_SEQUENCE = 0
Private Const CONST_RETURN_MAKE_CODE = 1
Private Const CONST_RETURN_MAKE_NAME = 2
Private Const CONST_RETURN_PART_CODE = 3
Private Const CONST_RETURN_PART_NAME = 4
Private Const CONST_RETURN_UNIT_NAME = 5
Private Const CONST_RETURN_QUANTITY = 6
Private Const CONST_RETURN_PRICE = 7
Private Const CONST_RETURN_TOTAL_PRICE = 8
Private Const CONST_FILL_IN = 9
Private Const CONST_PART_RETURN_D_ID = 10
Private Const CONST_RETURN_PART_ID = 11
Private Const CONST_RETURN_UNIT_ID = 12
Private Const CONST_RETURN_MAKE_ID = 13
Private Const CONST_PETROL_RET_MAP_ID = 14
Private Const CONST_PETROL_TRANS_REC_ID = 15
Private Const CONST_PETROL_GRADE_ID = 16
Private Const CONST_PETROL_GRADE_CODE = 17
Private Const CONST_PETROL_GRADE_DESC = 18
Private Const CONST_GRADE_UNIT_ID = 19
Private Const CONST_GRADE_UNIT_NAME = 20
Private Const CONST_GRADE_UNIT_PRICE = 21
Private Const CONST_GRADE_RET_QTY = 22

Private Const CONST_RETURN_DOC_STATUS_O = "O"   'จัดทำเอกสาร
Private Const CONST_RETURN_DOC_STATUS_S = "S"   'ส่งคลังพัสดุ
Private Const CONST_RETURN_DOC_STATUS_C = "C"   'รับแล้ว

Private Const CONST_SERVICE_OPTION_RETURN = "R"
Private Const CONST_SERVICE_OPTION_CANCEL = "C"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode

Private mPartReturnID As String
Private mPetrolControlID As String
Private mPetrolGradeID As String
Private mReturnMakeID As String
Private mReturnPartID As String
Private mDocNo As String
Private mDocSTATUS As String
Private mServiceOption As String
Private mFlagFrom753 As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let DocNo(DOC_NO As String)
   mDocNo = DOC_NO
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
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS749 = Nothing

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

   Call MySearchClick
   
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

   Call MySearchClick
   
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

Private Sub cmdUpdateDoc_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mDocSTATUS = CONST_RETURN_DOC_STATUS_S Then
      mMainMode = Edit
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
   ElseIf mDocSTATUS = CONST_RETURN_DOC_STATUS_C Then
      If MsgBox(GetMsg(Confirmation, "ยกเลิกการรับคืน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
      
      mServiceOption = CONST_SERVICE_OPTION_CANCEL
      If Not ApproveReturn Then
         GoTo BEFORE_EXIT
      End If
      
      If Not GetPetrolReturn Then
         GoTo BEFORE_EXIT
      End If
      
      mMainMode = Ready
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
   End If
   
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
   
   If Not GetPetrolReturn Then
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
   
   Call ClearMainData("DOC_NO")
   If Not GetPetrolReturn Then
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
      Call frmEMSS753.RefreshData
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
   Me.enabled = True
   If mskDate(index).enabled Then
      mskDate(index).SetFocus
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

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   i = grdData.row
   If i <= 0 Then
      GoTo BEFORE_EXIT
   End If
         
   mReturnMakeID = mCArray(i, CONST_RETURN_MAKE_ID)
   txtMakeCode.Text = mCArray(i, CONST_RETURN_MAKE_CODE)
   txtMakeName.Text = mCArray(i, CONST_RETURN_MAKE_NAME)
   mReturnPartID = mCArray(i, CONST_RETURN_PART_ID)
   txtPartCode.Text = mCArray(i, CONST_RETURN_PART_CODE)
   txtPartName.Text = mCArray(i, CONST_RETURN_PART_NAME)
   txtReturnUnitName.Text = mCArray(i, CONST_RETURN_UNIT_NAME)
   txtFillIn.Text = mCArray(i, CONST_FILL_IN)
   txtReturnPrice.Text = mCArray(i, CONST_RETURN_PRICE)
   txtReturnQuantity.Text = mCArray(i, CONST_RETURN_QUANTITY)
   txtReturnTotalPrice.Text = mCArray(i, CONST_RETURN_TOTAL_PRICE)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle
    
    Select Case index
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
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   Call ClearMainData("DOC_NO")
   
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

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "วันที่รับคืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtDocNo.enabled Then
         txtDocNo.SetFocus
      End If
   End If
   
   If Not GetPetrolReturn Then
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReturnPrice_Change()
On Error GoTo ErrHandle
   
   If Len(Trim$(txtReturnPrice.Text)) = 0 Or Len(Trim$(txtReturnQuantity.Text)) = 0 Then
      txtReturnTotalPrice.Text = "0.00"
      GoTo BEFORE_EXIT
   End If
   
   txtReturnTotalPrice.Text = Format_Number(CDbl(Format_Number(txtReturnPrice.Text, 2, False)) * CDbl(Format_Number(txtReturnQuantity.Text, 0, False)))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReturnPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReturnQuantity_Change()
On Error GoTo ErrHandle
   
   If Len(Trim$(txtReturnPrice.Text)) = 0 Or Len(Trim$(txtReturnQuantity.Text)) = 0 Then
      txtReturnTotalPrice.Text = "0.00"
      GoTo BEFORE_EXIT
   End If
   
   txtReturnTotalPrice.Text = Format_Number(CDbl(Format_Number(txtReturnPrice.Text, 2, False)) * CDbl(Format_Number(txtReturnQuantity.Text, 0, False)))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReturnQuantity_Change")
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

Private Sub MySearchClick()
On Error GoTo ErrHandle
   
   Dim Frm As frmEMSS750
   Set Frm = New frmEMSS750

   Frm.show vbModal

   If Not Frm.Selected Then
      GoTo BEFORE_EXIT
   End If

   txtDocNo.Text = Frm.DocNo

   If Not GetPetrolReturn Then
      GoTo BEFORE_EXIT
   End If

   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Set Frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   txtDocNo.TabIndex = index
   index = index + 1
   cmdDocNo.TabIndex = index
   index = index + 1
   mskDate(0).TabIndex = index
   index = index + 1
   cmdDate(0).TabIndex = index
   index = index + 1
   mskDate(1).TabIndex = index
   index = index + 1
   cmdDate(1).TabIndex = index
   index = index + 1
   txtFromSection.TabIndex = index
   index = index + 1
   txtToSection.TabIndex = index
   index = index + 1
   txtRemark.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   txtMakeCode.TabIndex = index
   index = index + 1
   txtPartCode.TabIndex = index
   index = index + 1
   txtFillIn.TabIndex = index
   index = index + 1
   txtReturnPrice.TabIndex = index
   index = index + 1
   txtReturnQuantity.TabIndex = index
   index = index + 1
   txtSendBy.TabIndex = index
   index = index + 1
   mskDate(2).TabIndex = index
   index = index + 1
   cboSendName.TabIndex = index
   index = index + 1
   mskDate(3).TabIndex = index
   index = index + 1
   cmdDate(3).TabIndex = index
   index = index + 1
   txtSendPosition.TabIndex = index
   index = index + 1
   cboReceiveName.TabIndex = index
   index = index + 1
   mskDate(4).TabIndex = index
   index = index + 1
   cmdDate(4).TabIndex = index
   index = index + 1
   txtReceivePosition.TabIndex = index
   index = index + 1
   cmdUpdateDoc(0).TabIndex = index
   index = index + 1
   cmdUpdateDoc(1).TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdPrint.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index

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
   
   txtMakeCode.MaxLength = 5
   txtPartCode.MaxLength = 20
   txtFillIn.MaxLength = 50
   txtReturnPrice.MaxValue = 100000000000000#
   txtReturnPrice.Alignment = vbRightJustify
   txtReturnPrice.InputStyle = eCurrency
   txtReturnQuantity.MaxValue = 999999
   txtReturnQuantity.Alignment = vbRightJustify
   txtReturnQuantity.InputStyle = eNumberHasComma
   
   txtSendBy.MaxLength = 100
   txtSendPosition.MaxLength = 100
   txtReceivePosition.MaxLength = 100

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
    
   SmartTab1.AddMenu ("รายการคืนน้ำมัน")
   SmartTab1.AddMenu ("ข้อมูลการลงนาม")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   cboSendName.Clone = gCboOfficer
   cboReceiveName.Clone = gCboOfficer
   
   cboSendName.LockLevel = cbsOffice
   cboReceiveName.LockLevel = cbsOffice
   
   If Len(mDocNo) <> 0 Then
      txtDocNo.Text = mDocNo
      If Not GetPetrolReturn Then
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

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่คืน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บรรจุใน", 2, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_RETURN_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_RET_MAP_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANS_REC_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_DESC", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GRADE_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "GRADE_UNIT_NAME", 0, jgexAlignCenter, , , False)
   

   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = False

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
         grdData.enabled = True
         
         If mDocSTATUS = CONST_RETURN_DOC_STATUS_S Then
            cmdUpdateDoc(0).Visible = True
            cmdUpdateDoc(1).Visible = False
            cmdUpdateDoc(0).enabled = cBoolTag(cmdUpdateDoc(0).tag)
         ElseIf mDocSTATUS = CONST_RETURN_DOC_STATUS_C Then
            cmdUpdateDoc(0).Visible = False
            cmdUpdateDoc(1).Visible = True
            cmdUpdateDoc(1).enabled = cBoolTag(cmdUpdateDoc(1).tag)
         Else
            cmdUpdateDoc(0).Visible = True
            cmdUpdateDoc(1).Visible = False
            cmdUpdateDoc(0).enabled = False
         End If
         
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

Private Sub ClearMainData(Optional clearOption As String = "")
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If clearOption = "" Then
            obj.Text = ""
         Else
            If clearOption = "DOC_NO" Then
               If obj.name <> "txtDocNo" Then
                  obj.Text = ""
               End If
            End If
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
      End If
   Next
   
   mDocSTATUS = ""
   mReturnMakeID = ""
   mReturnPartID = ""
   
   lblDocStatus.Caption = "สถานะ -"
   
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

Private Function GetPetrolReturn() As Boolean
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
   
   GetPetrolReturn = False
   
   strServiceName = "E3_GetPetrolReturn"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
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
   
   Call ClearMainData
   
   mPartReturnID = SASDGetValue(gSASc, lngSout, "PART_RETURN_ID")
   txtDocNo.Text = SASDGetValue(gSASc, lngSout, "DOC_NO")
   If SASDGetValue(gSASc, lngSout, "DOC_DATE") <> "" Then
      mskDate(0).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   End If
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
   If SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE") <> "" Then
      mskDate(3).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE"))
   End If
   txtSendPosition.Text = SASDGetValue(gSASc, lngSout, "SEND_POSITION")
   cboReceiveName.TextStamp (SASDGetValue(gSASc, lngSout, "RECEIVE_NAME"))
   If SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE") <> "" Then
      mskDate(4).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE"))
   End If
   txtReceivePosition.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "STATUS")
   lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(CONST_RETURN_MAKE_CODE, "RETURN_MAKE_CODE")
      Call .SetValue(CONST_RETURN_MAKE_NAME, "RETURN_MAKE_NAME")
      Call .SetValue(CONST_RETURN_PART_CODE, "RETURN_PART_CODE")
      Call .SetValue(CONST_RETURN_PART_NAME, "RETURN_PART_NAME")
      Call .SetValue(CONST_RETURN_UNIT_NAME, "RETURN_UNIT_NAME")
      Call .SetValue(CONST_RETURN_QUANTITY, "RETURN_QUANTITY")
      Call .SetValue(CONST_RETURN_PRICE, "RETURN_PRICE")
      Call .SetValue(CONST_RETURN_TOTAL_PRICE, "RETURN_TOTAL_PRICE")
      Call .SetValue(CONST_FILL_IN, "FILL_IN")
      Call .SetValue(CONST_PART_RETURN_D_ID, "PART_RETURN_D_ID")
      Call .SetValue(CONST_RETURN_PART_ID, "RETURN_PART_ID")
      Call .SetValue(CONST_RETURN_UNIT_ID, "RETURN_UNIT_ID")
      Call .SetValue(CONST_RETURN_MAKE_ID, "RETURN_MAKE_ID")
      Call .SetValue(CONST_PETROL_RET_MAP_ID, "PETROL_RET_MAP_ID")
      Call .SetValue(CONST_PETROL_TRANS_REC_ID, "PETROL_TRANS_REC_ID")
      Call .SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_PETROL_GRADE_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PETROL_GRADE_DESC, "PETROL_GRADE_DESC")
      Call .SetValue(CONST_GRADE_UNIT_ID, "GRADE_UNIT_ID")
      Call .SetValue(CONST_GRADE_UNIT_NAME, "GRADE_UNIT_NAME")
      Call .SetValue(CONST_GRADE_UNIT_PRICE, "GRADE_UNIT_PRICE")
      Call .SetValue(CONST_GRADE_RET_QTY, "GRADE_RET_QTY")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_SEQUENCE) = str(i + 1)
         pData(CONST_RETURN_MAKE_CODE) = .GetValue(CONST_RETURN_MAKE_CODE)
         pData(CONST_RETURN_MAKE_NAME) = .GetValue(CONST_RETURN_MAKE_NAME)
         pData(CONST_RETURN_PART_CODE) = .GetValue(CONST_RETURN_PART_CODE)
         pData(CONST_RETURN_PART_NAME) = .GetValue(CONST_RETURN_PART_NAME)
         pData(CONST_RETURN_UNIT_NAME) = .GetValue(CONST_RETURN_UNIT_NAME)
         pData(CONST_RETURN_QUANTITY) = Format_Number(.GetValue(CONST_RETURN_QUANTITY), 0)
         pData(CONST_RETURN_PRICE) = Format_Number(.GetValue(CONST_RETURN_PRICE))
         pData(CONST_RETURN_TOTAL_PRICE) = Format_Number(.GetValue(CONST_RETURN_TOTAL_PRICE))
         pData(CONST_FILL_IN) = .GetValue(CONST_FILL_IN)
         pData(CONST_PART_RETURN_D_ID) = .GetValue(CONST_PART_RETURN_D_ID)
         pData(CONST_RETURN_PART_ID) = .GetValue(CONST_RETURN_PART_ID)
         pData(CONST_RETURN_UNIT_ID) = .GetValue(CONST_RETURN_UNIT_ID)
         pData(CONST_RETURN_MAKE_ID) = .GetValue(CONST_RETURN_MAKE_ID)
         pData(CONST_PETROL_RET_MAP_ID) = .GetValue(CONST_PETROL_RET_MAP_ID)
         pData(CONST_PETROL_TRANS_REC_ID) = .GetValue(CONST_PETROL_TRANS_REC_ID)
         pData(CONST_PETROL_GRADE_ID) = .GetValue(CONST_PETROL_GRADE_ID)
         pData(CONST_PETROL_GRADE_CODE) = .GetValue(CONST_PETROL_GRADE_CODE)
         pData(CONST_PETROL_GRADE_DESC) = .GetValue(CONST_PETROL_GRADE_DESC)
         pData(CONST_GRADE_UNIT_ID) = .GetValue(CONST_GRADE_UNIT_ID)
         pData(CONST_GRADE_UNIT_NAME) = .GetValue(CONST_GRADE_UNIT_NAME)
         pData(CONST_GRADE_UNIT_PRICE) = Format_Number(.GetValue(CONST_GRADE_UNIT_PRICE))
         pData(CONST_GRADE_RET_QTY) = Format_Number(.GetValue(CONST_GRADE_RET_QTY))
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
      
      mCGridEx.Rebind
   End With
   
   txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   GetPetrolReturn = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolReturn")
   Err.Raise gErrhandler.LastErrNo, "GetPetrolReturn", gErrhandler.LastErrMsg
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

Private Function DecodeDocStatus(docStatus As String) As String
On Error GoTo ErrHandle

   Select Case docStatus
      Case CONST_RETURN_DOC_STATUS_O
         DecodeDocStatus = "จัดทำเอกสาร"
      Case CONST_RETURN_DOC_STATUS_S
         DecodeDocStatus = "ส่งคลังพัสดุ"
      Case CONST_RETURN_DOC_STATUS_C
         DecodeDocStatus = "รับแล้ว"
      Case Else
         DecodeDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
