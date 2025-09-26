VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS733 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS733.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยืนยันการจ่าย"
      Height          =   300
      Index           =   0
      Left            =   5820
      TabIndex        =   98
      Top             =   6600
      Width           =   1800
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   45
      TabIndex        =   12
      Top             =   0
      Width           =   11655
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   120
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   2280
         Width           =   4245
         _ExtentX        =   7488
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
         TabIndex        =   15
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6450
         TabIndex        =   16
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3330
         TabIndex        =   17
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   720
         TabIndex        =   18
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
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   1935
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   11415
         Begin VB.CheckBox chkFlagFuel 
            BackColor       =   &H00FFFFFF&
            Caption         =   "น้ำมันเชื้อเพลิง"
            Height          =   255
            Left            =   8060
            TabIndex        =   111
            Top             =   120
            Width           =   1575
         End
         Begin VB.OptionButton optReqType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เบิกเข้ารถบริการหล่อลื่น"
            Height          =   255
            Index           =   1
            Left            =   3840
            TabIndex        =   1
            Top             =   120
            Width           =   2055
         End
         Begin VB.CommandButton cmdMachine 
            Caption         =   "..."
            Height          =   300
            Left            =   8610
            Style           =   1  'Graphical
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   487
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   300
            Index           =   1
            Left            =   5280
            Style           =   1  'Graphical
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   847
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5280
            Style           =   1  'Graphical
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   487
            Width           =   315
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   480
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDoc_No1 
            Height          =   315
            Left            =   1290
            TabIndex        =   3
            Top             =   480
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.OptionButton optReqType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เบิกเข้าหน่วยบริการหล่อลื่น"
            Height          =   255
            Index           =   0
            Left            =   1320
            TabIndex        =   0
            Top             =   120
            Width           =   2295
         End
         Begin VB.OptionButton optReqType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เบิกลงเครื่องจักรกล"
            Height          =   255
            Index           =   2
            Left            =   6150
            TabIndex        =   2
            Top             =   120
            Width           =   1815
         End
         Begin EMS.SmartTextBox txtDoc_No2 
            Height          =   315
            Left            =   1290
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   840
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtFromOrg 
            Height          =   315
            Left            =   1290
            TabIndex        =   37
            Top             =   1200
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1290
            TabIndex        =   38
            Top             =   1560
            Width           =   9930
            _ExtentX        =   17515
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4200
            TabIndex        =   40
            Top             =   480
            Width           =   1050
            _ExtentX        =   1852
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
            Left            =   4200
            TabIndex        =   42
            Top             =   870
            Width           =   1050
            _ExtentX        =   1852
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtMachineDesc 
            Height          =   315
            Left            =   8940
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   480
            Width           =   2295
            _ExtentX        =   4048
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
         Begin EMS.SmartTextBox txtLastMeter 
            Height          =   315
            Left            =   7320
            TabIndex        =   45
            Top             =   840
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999999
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
         Begin EMS.SmartTextBox txtCurrentMeter 
            Height          =   315
            Left            =   10040
            TabIndex        =   46
            Top             =   840
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999999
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
         Begin EMS.SmartTextBox txtToUser 
            Height          =   315
            Left            =   4200
            TabIndex        =   47
            Top             =   1200
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   7320
            TabIndex        =   48
            Top             =   1200
            Width           =   3930
            _ExtentX        =   6932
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
         Begin MSMask.MaskEdBox mskMachineNo 
            Height          =   300
            Left            =   7320
            TabIndex        =   95
            Top             =   480
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.ComboBox cboLubCar 
            Height          =   315
            Left            =   7320
            Style           =   2  'Dropdown List
            TabIndex        =   96
            Top             =   480
            Width           =   1935
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   510
            TabIndex        =   35
            Top             =   1590
            Width           =   675
         End
         Begin VB.Label lblRequestOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            Height          =   195
            Left            =   6525
            TabIndex        =   34
            Top             =   1230
            Width           =   690
         End
         Begin VB.Label lblToUser 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3915
            TabIndex        =   33
            Top             =   1230
            Width           =   180
         End
         Begin VB.Label lblFromOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   915
            TabIndex        =   32
            Top             =   1230
            Width           =   270
         End
         Begin VB.Label lblCurrentMeter 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขไมล์ปัจจุบัน"
            Height          =   195
            Left            =   8925
            TabIndex        =   31
            Top             =   840
            Width           =   1050
         End
         Begin VB.Label lblLastMeter 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขไมล์ครั้งก่อน"
            Height          =   195
            Left            =   6090
            TabIndex        =   30
            Top             =   840
            Width           =   1125
         End
         Begin VB.Label lblF103Date 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-03"
            Height          =   255
            Left            =   3240
            TabIndex        =   28
            Top             =   870
            Width           =   885
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   3210
            TabIndex        =   27
            Top             =   510
            Width           =   915
         End
         Begin VB.Label lblF103No 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "พ.1-03 เลขที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   90
            TabIndex        =   26
            Top             =   870
            Width           =   1095
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ใบขอเบิกเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   90
            TabIndex        =   25
            Top             =   510
            Width           =   1095
         End
         Begin VB.Label lblService 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รถบริการหล่อลื่น"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5520
            TabIndex        =   97
            Top             =   503
            Width           =   1695
         End
         Begin VB.Label lblMachineNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5550
            TabIndex        =   29
            Top             =   510
            Width           =   1695
         End
      End
      Begin VB.Frame fra2 
         BackColor       =   &H00FFCD96&
         Height          =   3375
         Left            =   120
         TabIndex        =   20
         Top             =   2640
         Width           =   11415
         Begin VB.Frame fraApprPay 
            BackColor       =   &H00EECCAA&
            Caption         =   "จ่ายได้"
            Height          =   1575
            Left            =   7680
            TabIndex        =   87
            Top             =   120
            Width           =   3495
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   5
               Left            =   2250
               Style           =   1  'Graphical
               TabIndex        =   88
               TabStop         =   0   'False
               Top             =   1020
               Width           =   315
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   5
               Left            =   960
               TabIndex        =   89
               Top             =   1020
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboApprPayName 
               Height          =   315
               Left            =   420
               TabIndex        =   102
               Top             =   360
               Width           =   2715
               _ExtentX        =   4789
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
            Begin VB.Label lblApprPayName 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หัวหน้าพัสดุ"
               Height          =   195
               Left            =   1335
               TabIndex        =   91
               Top             =   720
               Width           =   825
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Index           =   3
               Left            =   600
               TabIndex        =   90
               Top             =   1020
               Width           =   315
            End
         End
         Begin VB.Frame fraReceive 
            BackColor       =   &H00EECCAA&
            Caption         =   "รับของเมื่อ"
            ForeColor       =   &H00000000&
            Height          =   1455
            Left            =   7680
            TabIndex        =   81
            Top             =   1800
            Width           =   3495
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   6
               Left            =   2130
               Style           =   1  'Graphical
               TabIndex        =   82
               TabStop         =   0   'False
               Top             =   330
               Width           =   315
            End
            Begin EMS.SmartTextBox txtReceivePos 
               Height          =   315
               Left            =   840
               TabIndex        =   83
               Top             =   1020
               Width           =   2175
               _ExtentX        =   3836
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
               Index           =   6
               Left            =   840
               TabIndex        =   84
               Top             =   330
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReceiveName 
               Height          =   315
               Left            =   840
               TabIndex        =   103
               Top             =   660
               Width           =   2385
               _ExtentX        =   4207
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
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้รับของ"
               Height          =   195
               Left            =   120
               TabIndex        =   86
               Top             =   660
               Width           =   555
            End
            Begin VB.Label lblReceivePos 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   120
               TabIndex        =   85
               Top             =   1020
               Width           =   600
            End
         End
         Begin VB.Frame fraApprReq 
            BackColor       =   &H00EECCAA&
            Caption         =   "ผู้อนุมัติให้เบิก"
            Height          =   1575
            Left            =   3840
            TabIndex        =   75
            Top             =   120
            Width           =   3615
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   2370
               Style           =   1  'Graphical
               TabIndex        =   76
               TabStop         =   0   'False
               Top             =   1080
               Width           =   315
            End
            Begin EMS.SmartTextBox txtApprReqPos 
               Height          =   315
               Left            =   1080
               TabIndex        =   77
               Top             =   720
               Width           =   2055
               _ExtentX        =   3625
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
               Left            =   1080
               TabIndex        =   78
               Top             =   1080
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboApprReqName 
               Height          =   315
               Left            =   450
               TabIndex        =   101
               Top             =   330
               Width           =   2715
               _ExtentX        =   4789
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
            Begin VB.Label lblApprReqPos 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   360
               TabIndex        =   80
               Top             =   720
               Width           =   600
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               Height          =   195
               Index           =   2
               Left            =   720
               TabIndex        =   79
               Top             =   1080
               Width           =   315
            End
         End
         Begin VB.Frame fraAccount 
            BackColor       =   &H00EECCAA&
            Caption         =   "ลงบัญชีพัสดุเมื่อ"
            Height          =   1455
            Left            =   3840
            TabIndex        =   71
            Top             =   1800
            Width           =   3615
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   2160
               Style           =   1  'Graphical
               TabIndex        =   72
               TabStop         =   0   'False
               Top             =   420
               Width           =   315
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   4
               Left            =   870
               TabIndex        =   73
               Top             =   420
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboAccountName 
               Height          =   315
               Left            =   840
               TabIndex        =   108
               Top             =   750
               Width           =   2565
               _ExtentX        =   4524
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
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บัญชีพัสดุ"
               Height          =   195
               Left            =   120
               TabIndex        =   74
               Top             =   780
               Width           =   660
            End
         End
         Begin VB.Frame fraReq 
            BackColor       =   &H00EECCAA&
            Caption         =   "ผู้เบิก"
            ForeColor       =   &H00FF0000&
            Height          =   1575
            Left            =   240
            TabIndex        =   68
            Top             =   120
            Width           =   3375
            Begin EMS.ComboSelect cboReqName 
               Height          =   315
               Left            =   330
               TabIndex        =   100
               Top             =   420
               Width           =   2715
               _ExtentX        =   4789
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
            Begin EMS.SmartTextBox txtReqPos 
               Height          =   315
               Left            =   1080
               TabIndex        =   69
               Top             =   840
               Width           =   1935
               _ExtentX        =   3413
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
            Begin VB.Label lblReqPos 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   360
               TabIndex        =   70
               Top             =   840
               Width           =   600
            End
         End
         Begin VB.Frame fraPay 
            BackColor       =   &H00EECCAA&
            Caption         =   "จ่ายเมื่อ"
            ForeColor       =   &H00000000&
            Height          =   1455
            Left            =   240
            TabIndex        =   64
            Top             =   1800
            Width           =   3375
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   2
               Left            =   2040
               Style           =   1  'Graphical
               TabIndex        =   65
               TabStop         =   0   'False
               Top             =   420
               Width           =   315
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   2
               Left            =   750
               TabIndex        =   66
               Top             =   420
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboPayName 
               Height          =   315
               Left            =   720
               TabIndex        =   107
               Top             =   780
               Width           =   2565
               _ExtentX        =   4524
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
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "คลังพัสดุ"
               Height          =   195
               Left            =   90
               TabIndex        =   67
               Top             =   780
               Width           =   585
            End
         End
      End
      Begin VB.Frame fra1 
         BackColor       =   &H00FFCD96&
         Height          =   3375
         Left            =   120
         TabIndex        =   19
         Top             =   2640
         Width           =   11415
         Begin VB.CommandButton cmdDelete2 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   94
            Top             =   2760
            Width           =   1245
         End
         Begin VB.CommandButton cmdEdit2 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   93
            Top             =   2400
            Width           =   1245
         End
         Begin VB.CommandButton cmdAdd2 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   92
            Top             =   2040
            Width           =   1245
         End
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   300
            Left            =   2680
            Style           =   1  'Graphical
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   2047
            Width           =   315
         End
         Begin VB.CommandButton cmdPart 
            Caption         =   "..."
            Height          =   300
            Left            =   2680
            Style           =   1  'Graphical
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   2407
            Width           =   315
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1755
            Left            =   120
            TabIndex        =   49
            Top             =   180
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   3096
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
            Column(1)       =   "frmEMSS733.frx":0005
            Column(2)       =   "frmEMSS733.frx":00CD
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS733.frx":0171
            FormatStyle(2)  =   "frmEMSS733.frx":0251
            FormatStyle(3)  =   "frmEMSS733.frx":03AD
            FormatStyle(4)  =   "frmEMSS733.frx":045D
            FormatStyle(5)  =   "frmEMSS733.frx":0511
            FormatStyle(6)  =   "frmEMSS733.frx":05E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS733.frx":06A1
         End
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1440
            TabIndex        =   55
            Top             =   2040
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1440
            TabIndex        =   56
            Top             =   2400
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   1440
            TabIndex        =   57
            Top             =   2760
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   3960
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   2760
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
         Begin EMS.SmartTextBox txtReqDesc 
            Height          =   315
            Left            =   6480
            TabIndex        =   61
            Top             =   2760
            Width           =   3495
            _ExtentX        =   6165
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   3030
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   2040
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
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   3030
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   2400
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
         Begin VB.CommandButton cmdSave2 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   105
            Top             =   2040
            Width           =   1245
         End
         Begin VB.CommandButton cmdCancel2 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   104
            Top             =   2400
            Width           =   1245
         End
         Begin VB.Label lblReqDesc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใช้งาน"
            Height          =   195
            Left            =   5910
            TabIndex        =   54
            Top             =   2790
            Width           =   465
         End
         Begin VB.Label lblUnitName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   195
            Left            =   3210
            TabIndex        =   53
            Top             =   2790
            Width           =   645
         End
         Begin VB.Label lblAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   52
            Top             =   2760
            Width           =   495
         End
         Begin VB.Label lblPart 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   375
            TabIndex        =   51
            Top             =   2400
            Width           =   960
         End
         Begin VB.Label lblMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   750
            TabIndex        =   50
            Top             =   2040
            Width           =   585
         End
      End
      Begin VB.Label lblCreaterFlag 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้จัดทำเอกสาร -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5160
         TabIndex        =   109
         Top             =   2310
         Width           =   1095
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8550
         TabIndex        =   106
         Top             =   2310
         Width           =   555
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   24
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
         TabIndex        =   23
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
         TabIndex        =   22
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
         TabIndex        =   21
         Top             =   6060
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   6
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   7
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   8
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4680
      TabIndex        =   9
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   11
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   5
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   10
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   99
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยกเลิกการจ่าย"
      Height          =   300
      Index           =   1
      Left            =   5820
      TabIndex        =   110
      Top             =   6600
      Width           =   1800
   End
End
Attribute VB_Name = "frmEMSS733"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS733"
Private Const FORM_TITLE = "ใบสั่งจ่ายน้ำมัน พ.1-03 (จากคลังพัสดุ)"
Private Const SCREEN_ID = "EMSS733"

Private Const CONST_COL_COUNT = 16

Private Const CONST_SEQUENCE = 0
Private Const CONST_MAKE_NAME = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_UNIT_SHORT_NAME = 4
Private Const CONST_PETROL_QUANTITY = 5
Private Const CONST_PETROL_PAY_QUNT = 6
Private Const CONST_PREV_QUANTITY = 7
Private Const CONST_PREV_DATE = 8
Private Const CONST_REQ_DESC = 9
Private Const CONST_PETROL_REQ_ID = 10
Private Const CONST_PART_ID = 11
Private Const CONST_MAKE_ID = 12
Private Const CONST_MAKE_CODE = 13
Private Const CONST_UNIT_ID = 14
Private Const CONST_UNIT_CODE = 15

Private Const CONST_STATUS_O = "O"     'จัดทำเอกสาร
Private Const CONST_STATUS_S = "S"     'ส่งเบิกคลัง
Private Const CONST_STATUS_C = "C"     'จ่ายแล้ว
Private Const CONST_STATUS_R = "R"     'รับเข้าหน่วย/รถบริการหล่อลื่นแล้ว

Private Const CONST_CREATER_FLAG_LUBRICATE = "L"
Private Const CONST_CREATER_FLAG_STOCK = "S"

Private Const CONST_REQ_TYPE_L = "L"
Private Const CONST_REQ_TYPE_C = "C"
Private Const CONST_REQ_TYPE_E = "E"

Private Const CONST_SERVICE_OPTION_1 = "1"   '(Get)กรณีกดปุ่ม ค้นหา
Private Const CONST_SERVICE_OPTION_2 = "2"   '(Get)กรณีกดปุ่ม เพิ่ม
Private Const CONST_SERVICE_OPTION_A = "A"  '(Upd)Update All
Private Const CONST_SERVICE_OPTION_S = "S"  '(Upd)Update Status Only

Private Const CONST_SERVICE_OPTION_PETROL = "P"
Private Const CONST_SERVICE_OPTION_CANCEL = "C"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mFlagLoadComplete As Boolean
Private mFlagNoneLubCar As Boolean
Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mCreaterFlag As String
Private mDOH_ID As String
Private mCarID() As String
Private mMakeID As String
Private mPartID As String
Private pData() As String
Private mServiceOption1 As String
Private mServiceOption2 As String
Private mDocNo As String
Private mPetrolReqID As String
Private mStatus As String
Private mTmpDocNo As String
Private mFlagProcessByUser As Boolean
Private mFlagMakeCodeOK As Boolean
Private mFlagPartCodeOK As Boolean
Private mFlagApproveMode As Boolean
Private mFlagFuel As String

'###############################################
'##                                              Property                                                   ##
'###############################################

Public Property Let SetCreaterFlag(pCreaterFlag As String)
   mCreaterFlag = pCreaterFlag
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
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdUpdateDoc(0).tag = "APPROVE"
   cmdUpdateDoc(1).tag = "CANCEL-APPROVE"
   cmdPrint.tag = "PRINT"
   
   Call InitForm_Style(Me)
   
   'Tab
   fra1.BackColor = COLOR_TAB_PANEL
   fra2.BackColor = COLOR_TAB_PANEL
   fraAccount.BackColor = COLOR_TAB_PANEL
   fraApprPay.BackColor = COLOR_TAB_PANEL
   fraApprReq.BackColor = COLOR_TAB_PANEL
   fraPay.BackColor = COLOR_TAB_PANEL
   fraReceive.BackColor = COLOR_TAB_PANEL
   fraReq.BackColor = COLOR_TAB_PANEL
   
   Call InitGrdData
   Call InitData
   Call ListPetrolReqLubCar
   
   mskMachineNo.Mask = GetDohMask
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   Call SetTabIndex
   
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
   Set frmEMSS733 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mServiceOption1 = CONST_SERVICE_OPTION_2
   
   Call ClearMainData
   
   Call GetPetrolReq
      
   mMainMode = Add
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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
   
   mskDate(2).Text = gConstMskDate
   
   mMainMode = Edit
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบสั่งจ่ายน้ำมัน"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeletePetrolReq Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long
   Dim clsReport As clsReport
   
   Set clsReport = New clsRptEMSF305_1
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mDocNo, "DOC_NO")
   Call clsReport.AddParam(gCurrBudgetType, "BUDGET_TYPE")
   Call clsReport.AddParam(gUser.Org_ID, "ORG_ID")
'   Call clsReport.AddParam("S", "CREATER_FLAG")
   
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
   
   Select Case mStatus
      Case CONST_STATUS_O, CONST_STATUS_S

         mFlagApproveMode = True

         mMainMode = Edit
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
            
      Case CONST_STATUS_C
            If MsgBox(GetMsg(Confirmation, "ยกเลิกการจ่าย "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
               GoTo BEFORE_EXIT
            End If
            
            If Not CancelPetrolReq Then
               GoTo BEFORE_EXIT
            End If
            
            If Not GetPetrolReq Then
               GoTo BEFORE_EXIT
            End If
            
            mMainMode = Ready
            mSubMode = Initial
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
   
   If Not mFlagApproveMode Then
      
      If mMainMode = Add Then
         If Not InsertPetrolReq Then
            GoTo BEFORE_EXIT
         End If
      ElseIf mMainMode = Edit Then
         mServiceOption2 = CONST_SERVICE_OPTION_A
         If Not UpdatePetrolReq Then
            GoTo BEFORE_EXIT
         End If
      Else
         GoTo BEFORE_EXIT
      End If
      
      mServiceOption1 = CONST_SERVICE_OPTION_1
      If Not GetPetrolReq Then
         GoTo BEFORE_EXIT
      End If
      
      mMainMode = Ready
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
   Else
      If Not ValidateApprove Then
         GoTo BEFORE_EXIT
      End If

      mServiceOption2 = CONST_SERVICE_OPTION_PETROL
      If Not ApprovePetrolReq Then
         GoTo BEFORE_EXIT
      End If
      
      If Not GetPetrolReq Then
         GoTo BEFORE_EXIT
      End If
      
      mFlagApproveMode = False
      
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
   
   If mMainMode = Add Then
      Call ClearMainData
      mMainMode = Initial
      mSubMode = Initial
   ElseIf mMainMode = Edit Then
      Call ClearMainData("1")
      If Not GetPetrolReq Then
         GoTo BEFORE_EXIT
      End If
      mMainMode = Ready
      mSubMode = Initial
   End If
   
   mFlagApproveMode = False
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalendar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS851
   Dim mCollect As clsMake
   
   Set frm = New frmEMSS851
    frm.show vbModal, Me
    
    If frm.gConfirm Then
      Set mCollect = frm.gClsMake
      mMakeID = mCollect.MakeID
      txtMakeCode.Text = mCollect.MakeCode
      txtMakeName.Text = mCollect.MakeName
      
      mFlagMakeCodeOK = True
    End If
    
    Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS831
   Dim mCollect As clsPart
   
   Set frm = New frmEMSS831
   Set mCollect = New clsPart
   
   frm.gMakeCode = Trim$(txtMakeCode.Text)
   frm.gPartTypeCode = PART_TYPE_LUBRICATE  'น้ำมัน
   
   If optReqType.Item(2).value = True Then
      If chkFlagFuel.value = Checked Then
         frm.gPartTypeCode = PART_TYPE_FUEL
         frm.gFlagFuel = "Y"
      Else
         frm.gFlagFuel = "N"
      End If
   Else
      frm.gFlagFuel = "N"
   End If
   
   frm.show vbModal
   
   If frm.gConfirm Then
      Set mCollect = frm.gClsPart
      txtMakeCode.Text = mCollect.MakeCode
      txtMakeName.Text = mCollect.MakeName
      txtPartCode.Text = mCollect.PartCode
      txtPartName.Text = mCollect.PartName
      txtUnit.Text = mCollect.UnitName
      
      mMakeID = mCollect.MakeID
      mPartID = mCollect.PartID
      
      mFlagMakeCodeOK = True
      mFlagPartCodeOK = True
  End If
    
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachine_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS_301
   Set frm = New frmEMSS_301
   frm.UnLockOrg = True
   frm.show vbModal, Me
   
   If frm.gConfirm Then
      mskMachineNo.Text = frm.gDOH_NO
   End If
   
   Unload frm
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachine_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   
   mSubMode = Add
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If Not ValidateSubData(True) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckPart Then
      GoTo BEFORE_EXIT
   End If
   
   i = grdData.row
   
   If mCArray.data(i, CONST_PART_ID) <> mPartID Then
      mCArray(i, CONST_PETROL_PAY_QUNT) = ""
      mCArray(i, CONST_PREV_QUANTITY) = ""
      mCArray(i, CONST_PREV_DATE) = ""
   End If
   
   mCArray.data(i, CONST_MAKE_ID) = mMakeID
   mCArray.data(i, CONST_MAKE_CODE) = txtMakeCode.Text
   mCArray.data(i, CONST_MAKE_NAME) = txtMakeName.Text
   mCArray.data(i, CONST_PART_ID) = mPartID
   mCArray.data(i, CONST_PART_CODE) = txtPartCode.Text
   mCArray.data(i, CONST_PART_NAME) = txtPartName.Text
   mCArray.data(i, CONST_UNIT_SHORT_NAME) = txtUnit.Text
   mCArray.data(i, CONST_PETROL_QUANTITY) = Format_Number(txtAmount.Text, 1, True)
   mCArray.data(i, CONST_REQ_DESC) = Trim$(txtReqDesc.Text)
      
   mCGridEx.RefreshRowIndex (i)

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

Private Sub cmdDelete2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการสั่งจ่ายน้ำมัน "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.data(i, CONST_SEQUENCE) = i
      Next i
   End If
   
   mCGridEx.Rebind
   
   mSubMode = Ready
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete2_Click")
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
   
   Dim i As Integer
   Dim pData(CONST_COL_COUNT - 1) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckPart Then
   GoTo BEFORE_EXIT
   End If
   
   pData(CONST_SEQUENCE) = mCArray.ItemCount + 1
   pData(CONST_MAKE_ID) = mMakeID
   pData(CONST_MAKE_CODE) = txtMakeCode.Text
   pData(CONST_MAKE_NAME) = txtMakeName.Text
   pData(CONST_PART_ID) = mPartID
   pData(CONST_PART_CODE) = txtPartCode.Text
   pData(CONST_PART_NAME) = txtPartName.Text
   pData(CONST_UNIT_SHORT_NAME) = txtUnit.Text
   pData(CONST_PETROL_QUANTITY) = Format_Number(txtAmount.Text, 1, True)
   pData(CONST_REQ_DESC) = Trim$(txtReqDesc.Text)
   
   mCArray.Add (pData)
   mCGridEx.Rebind

   Call ClearSubData
   Me.Enabled = True
   If txtMakeCode.Enabled Then
      txtMakeCode.SetFocus
   End If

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

Private Sub cmdCancel2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then
      grdData.row = mCArray.ItemCount
   End If
   
   mSubMode = Ready
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub optReqType_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
   
      Case 0
         lblMachineNo.Visible = False
         mskMachineNo.Visible = False
         cmdMachine.Visible = False
         txtMachineDesc.Visible = False
          
         lblService.Visible = False
         cboLubCar.Visible = False
         chkFlagFuel.Visible = False
         
      Case 1
          lblMachineNo.Visible = False
          mskMachineNo.Visible = False
          cmdMachine.Visible = False
          txtMachineDesc.Visible = False
          chkFlagFuel.Visible = False
          
          lblService.Visible = True
          cboLubCar.Visible = True
                    
      Case 2
         lblMachineNo.Visible = True
         mskMachineNo.Visible = True
         cmdMachine.Visible = True
         txtMachineDesc.Visible = True
         chkFlagFuel.Visible = True
         
         lblService.Visible = False
         cboLubCar.Visible = False
         
    End Select

   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
End Sub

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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_Change()
On Error GoTo ErrHandle
   
   If mskMachineNo.Text = gConstMachineFormat8 Or mskMachineNo.Text = gConstMachineFormat9 Then
      txtMachineDesc.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(mskMachineNo, True, , , False) Then
      txtMachineDesc.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEquip("1") Then
      mskMachineNo.Text = ClearMskEd(mskMachineNo)
      txtMachineDesc.Text = ""
      mDOH_ID = ""
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEquip Then
      mskMachineNo.Text = ClearMskEd(mskMachineNo)
      txtMachineDesc.Text = ""
      mDOH_ID = ""
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No1_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Ready And mMainMode <> Initial Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData("1")
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No1_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or (mMainMode <> Initial And mMainMode <> Ready) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDoc_No1.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ใบขอเบิกเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDoc_No1.Enabled Then
         txtDoc_No1.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mServiceOption1 = CONST_SERVICE_OPTION_1
   mDocNo = Trim$(txtDoc_No1.Text)
   
   If Not GetPetrolReq Then
      GoTo BEFORE_EXIT
   End If
   
   If optReqType(2).value Then
      If Not GetEquip("1") Then
         GoTo BEFORE_EXIT
      End If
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No1_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   
   If Not mFlagProcessByUser Or Not mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = ""
   txtMakeName.Text = ""
   mPartID = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   
   mFlagMakeCodeOK = False
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsMake
   
   If KeyAscii <> vbKeyReturn Or mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMake(cls, txtMakeCode.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = cls.MakeCode
   txtMakeName.Text = cls.MakeName
   mMakeID = cls.MakeID
   
   mFlagMakeCodeOK = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle
   
   If Not mFlagProcessByUser Or Not mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = ""
   txtPartName.Text = ""
   txtUnit.Text = ""
   txtAmount.Text = ""
   txtReqDesc.Text = ""
   
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsInventory
   Dim sPartTypeCode As String
   
   If KeyAscii <> vbKeyReturn Or mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   sPartTypeCode = PART_TYPE_LUBRICATE
   If chkFlagFuel.Visible Then
      If chkFlagFuel.value = Checked Then
         sPartTypeCode = PART_TYPE_FUEL
         mFlagFuel = "Y"
      Else
         mFlagFuel = "N"
      End If
   Else
      mFlagFuel = "N"
   End If
   
   If Not GetInventory(cls, mMakeID, txtPartCode.Text, sPartTypeCode, True, mPartID, mFlagFuel) Then
    GoTo BEFORE_EXIT
   End If
   
   txtPartCode.Text = cls.PartCode
   txtPartName.Text = cls.PartName
   mPartID = cls.PartID
   txtUnit.Text = cls.UnitName
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyPress")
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
      
      txtMakeCode.Text = mCArray(grdData.row, CONST_MAKE_CODE)
      txtMakeName.Text = mCArray(grdData.row, CONST_MAKE_NAME)
      txtPartCode.Text = mCArray(grdData.row, CONST_PART_CODE)
      txtPartName.Text = mCArray(grdData.row, CONST_PART_NAME)
      txtAmount.Text = mCArray(grdData.row, CONST_PETROL_QUANTITY)
      txtReqDesc.Text = mCArray(grdData.row, CONST_REQ_DESC)
      txtUnit.Text = mCArray(grdData.row, CONST_UNIT_SHORT_NAME)
      mMakeID = mCArray(grdData.row, CONST_MAKE_ID)
      mPartID = mCArray(grdData.row, CONST_PART_ID)
      
      mFlagMakeCodeOK = True
      mFlagPartCodeOK = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReqName_Change()
   txtReqPos.Text = cboReqName.Text2
End Sub

Private Sub cboReqName_Click()
   txtReqPos.Text = cboReqName.Text2
End Sub

Private Sub cboApprReqName_Change()
   txtApprReqPos.Text = cboApprReqName.Text2
End Sub

Private Sub cboApprReqName_Click()
   txtApprReqPos.Text = cboApprReqName.Text2
End Sub

Private Sub cboReceiveName_Change()
   txtReceivePos.Text = cboReceiveName.Text2
End Sub

Private Sub cboReceiveName_Click()
   txtReceivePos.Text = cboReceiveName.Text2
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
        If i = 1 Or i = 2 Then cmdDate(i).Enabled = False
    Next i
    
   SmartTab1.AddMenu ("รายการสั่งจ่ายน้ำมัน")
   SmartTab1.AddMenu ("ข้อมูลการลงนาม")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   cboReqName.Clone = gCboOfficer
   cboApprReqName.Clone = gCboOfficer
   cboApprPayName.Clone = gCboOfficer
   cboPayName.Clone = gCboOfficer
   cboAccountName.Clone = gCboOfficer
   cboReceiveName.Clone = gCboOfficer
   
   cboReqName.LockLevel = cbsOffice
   cboApprReqName.LockLevel = cbsOffice
   cboApprPayName.LockLevel = cbsOffice
   cboPayName.LockLevel = cbsOffice
   cboAccountName.LockLevel = cbsOffice
   cboReceiveName.LockLevel = cbsOffice
   
   optReqType(0).value = True
   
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
      If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTab Then
         obj.TabStop = True
      ElseIf TypeOf obj Is SmartTab Then
         obj.TabStop = False
      End If
   Next
   
   Index = 0
   optReqType(0).TabIndex = Index
   Index = Index + 1
   optReqType(1).TabIndex = Index
   Index = Index + 1
   optReqType(2).TabIndex = Index
   Index = Index + 1
   chkFlagFuel.TabIndex = Index
   Index = Index + 1
   txtDoc_No1.TabIndex = Index
   Index = Index + 1
   cmdDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   cboLubCar.TabIndex = Index
   Index = Index + 1
   mskMachineNo.TabIndex = Index
   Index = Index + 1
   cmdMachine.TabIndex = Index
   Index = Index + 1
   txtDoc_No2.TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtLastMeter.TabIndex = Index
   Index = Index + 1
   txtCurrentMeter.TabIndex = Index
   Index = Index + 1
   txtFromOrg.TabIndex = Index
   Index = Index + 1
   txtToUser.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
'   index = index + 1
'   SmartTab1.TabIndex = index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtMakeCode.TabIndex = Index
   Index = Index + 1
   cmdMake.TabIndex = Index
   Index = Index + 1
   txtPartCode.TabIndex = Index
   Index = Index + 1
   cmdPart.TabIndex = Index
   Index = Index + 1
   txtAmount.TabIndex = Index
   Index = Index + 1
   txtReqDesc.TabIndex = Index
   Index = Index + 1
   cmdAdd2.TabIndex = Index
   Index = Index + 1
   cmdEdit2.TabIndex = Index
   Index = Index + 1
   cmdDelete2.TabIndex = Index
   Index = Index + 1
   cmdSave2.TabIndex = Index
   Index = Index + 1
   cmdCancel2.TabIndex = Index
   Index = Index + 1
   cboReqName.TabIndex = Index
   Index = Index + 1
   txtReqPos.TabIndex = Index
   Index = Index + 1
   cboApprReqName.TabIndex = Index
   Index = Index + 1
   txtApprReqPos.TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   cboApprPayName.TabIndex = Index
   Index = Index + 1
   mskDate(5).TabIndex = Index
   Index = Index + 1
   cmdDate(5).TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   cboPayName.TabIndex = Index
   Index = Index + 1
   mskDate(4).TabIndex = Index
   Index = Index + 1
   cmdDate(4).TabIndex = Index
   Index = Index + 1
   cboAccountName.TabIndex = Index
   Index = Index + 1
   mskDate(6).TabIndex = Index
   Index = Index + 1
   cmdDate(6).TabIndex = Index
   Index = Index + 1
   cboReceiveName.TabIndex = Index
   Index = Index + 1
   txtReceivePos.TabIndex = Index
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
   cmdUpdateDoc(0).TabIndex = Index
   Index = Index + 1
   cmdUpdateDoc(1).TabIndex = Index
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

Private Sub MySeachClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS735
   
   Set frm = New frmEMSS735
'   frm.CreaterFlag = "S"
   frm.show vbModal
   
   If Not frm.GetFlagSelected Then
      GoTo BEFORE_EXIT
   End If
   
   mServiceOption1 = CONST_SERVICE_OPTION_1
   txtDoc_No1.Text = frm.getDocNo
   mDocNo = Trim$(txtDoc_No1.Text)
   
   If Not GetPetrolReq Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเบิก", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนจ่าย", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเบิกครั้งสุดท้าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เบิกครั้งสุดท้าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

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

Private Function ListPetrolReqLubCar() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   Dim i As Integer
   Dim strDOH_ID As String
   Dim strDOH_NO As String
   Const CONST_DOH_ID = 0
   Const CONST_DOH_NO = 1

   ListPetrolReqLubCar = False
   
   strServiceName = "E7_LstPetrolReqLubCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   
   If lngRowCount = 0 Then
      mFlagNoneLubCar = True
      GoTo BEFORE_EXIT
   Else
      mFlagNoneLubCar = False
   End If
   
   ReDim aStart(lngColCount - 1) As Long
   ReDim aString(lngColCount - 1) As String
   ReDim aEof(lngColCount - 1) As Boolean
   ReDim mCarID(lngRowCount) As String

   cboLubCar.Clear
   
   For i = 0 To lngColCount - 1
      aStart(i) = 1
   Next i
      
   aString(CONST_DOH_ID) = SASDGetValue(gSASc, lngSout, "DOH_ID")
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   
   For i = 0 To lngRowCount - 1
   
      strDOH_ID = GetParam(aString(CONST_DOH_ID), aStart(CONST_DOH_ID), aEof(CONST_DOH_ID))
      strDOH_NO = GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO))
      
      mCarID(i) = strDOH_ID
      cboLubCar.AddItem Format_Machine(strDOH_NO)
      
   Next i
   
   cboLubCar.listindex = 0
   ListPetrolReqLubCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolReqLubCar")
   Err.Raise gErrhandler.LastErrNo, "ListPetrolReqLubCar", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolReq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pFlagFuel As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strReqType As String
   
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   GetPetrolReq = False
   
   strServiceName = "E7_GetPetrolReq"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If mServiceOption1 = CONST_SERVICE_OPTION_1 Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mDocNo) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption1) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If mServiceOption1 = CONST_SERVICE_OPTION_2 Then
      If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   If mServiceOption1 <> CONST_SERVICE_OPTION_2 Then
      mDocNo = SASDGetValue(gSASc, lngSout, "DOC_NO")
      txtDoc_No1.Text = mDocNo
      
      Call ClearMainData("1")
      
      mPetrolReqID = SASDGetValue(gSASc, lngSout, "PT_REQ_ID")
      strReqType = SASDGetValue(gSASc, lngSout, "REQ_TYPE")
      Select Case strReqType
         Case CONST_REQ_TYPE_L
            optReqType(0).value = True
         Case CONST_REQ_TYPE_C
            optReqType(1).value = True
            For i = 0 To cboLubCar.ListCount - 1
               If cboLubCar.List(i) = Format_Machine(SASDGetValue(gSASc, lngSout, "DOH_CAR_NO")) Then
                  cboLubCar.listindex = i
               End If
            Next i
         Case CONST_REQ_TYPE_E
            optReqType(2).value = True
            chkFlagFuel.Visible = True
            mskMachineNo.Text = Format_Machine(SASDGetValue(gSASc, lngSout, "DOH_NO"))
            pFlagFuel = SASDGetValue(gSASc, lngSout, "FLAG_FUEL")
            If pFlagFuel = "Y" Then
               chkFlagFuel.value = Checked
            Else
               chkFlagFuel.value = Unchecked
            End If
      End Select
      
      mskDate(0).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
      txtDoc_No2.Text = SASDGetValue(gSASc, lngSout, "F103_NO")
      If SASDGetValue(gSASc, lngSout, "F103_DATE") <> "" Then
         mskDate(1).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "F103_DATE"))
      Else
         mskDate(1).Text = gConstMskDate
      End If
      txtLastMeter.Text = SASDGetValue(gSASc, lngSout, "LAST_METER")
      txtCurrentMeter.Text = SASDGetValue(gSASc, lngSout, "CURRENT_METER")
      txtFromOrg.Text = SASDGetValue(gSASc, lngSout, "FROM_ORG")
      txtToUser.Text = SASDGetValue(gSASc, lngSout, "TO_USER")
      txtOrgName.Text = SASDGetValue(gSASc, lngSout, "REQUEST_ORG")
      txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
      
      cboReqName.Text = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
      txtReqPos.Text = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
      If SASDGetValue(gSASc, lngSout, "PAY_DATE") <> "" Then
         mskDate(2).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "PAY_DATE"))
      End If
      cboPayName.Text = SASDGetValue(gSASc, lngSout, "PAY_NAME")
      cboApprReqName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_NAME")
      txtApprReqPos.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_POSITION")
      If SASDGetValue(gSASc, lngSout, "APPROVE_REQ_DATE") <> "" Then
         mskDate(3).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "APPROVE_REQ_DATE"))
      Else
         mskDate(3).Text = gConstMskDate
      End If
      If SASDGetValue(gSASc, lngSout, "ACCOUNT_DATE") <> "" Then
         mskDate(4).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "ACCOUNT_DATE"))
      Else
         mskDate(4).Text = gConstMskDate
      End If
      cboAccountName.Text = SASDGetValue(gSASc, lngSout, "ACCOUNT_NAME")
      cboApprPayName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_PAY_NAME")
      If SASDGetValue(gSASc, lngSout, "APPROVE_PAY_DATE") <> "" Then
         mskDate(5).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "APPROVE_PAY_DATE"))
      Else
         mskDate(5).Text = gConstMskDate
      End If
      If SASDGetValue(gSASc, lngSout, "RECEIVE_DATE") <> "" Then
         mskDate(6).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "RECEIVE_DATE"))
      Else
         mskDate(6).Text = gConstMskDate
      End If
      cboReceiveName.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_NAME")
      txtReceivePos.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
      mStatus = SASDGetValue(gSASc, lngSout, "STATUS")
      lblStatus.Caption = GetDocStatus(mStatus)
      
      txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
      txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
      txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
      txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
      
      mCreaterFlag = SASDGetValue(gSASc, lngSout, "CREATER_FLAG")
      lblCreaterFlag.Caption = GetCreaterFlag(mCreaterFlag)
   
      lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
      lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
      ReDim pData(CONST_COL_COUNT - 1) As String
      ReDim aStart(CONST_COL_COUNT - 1) As Long
      ReDim aString(CONST_COL_COUNT - 1) As String
      ReDim aEof(CONST_COL_COUNT - 1) As Boolean
      
      For i = 0 To CONST_COL_COUNT - 1
         aStart(i) = 1
      Next i
      
      aString(CONST_SEQUENCE) = ""
      aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
      aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
      aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
      aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
      aString(CONST_PETROL_QUANTITY) = SASDGetValue(gSASc, lngSout, "PETROL_QUANTITY")
      aString(CONST_PETROL_PAY_QUNT) = SASDGetValue(gSASc, lngSout, "PETROL_PAY_QUNT")
      aString(CONST_PREV_QUANTITY) = SASDGetValue(gSASc, lngSout, "PREVIOUS_QUANTITY")
      aString(CONST_PREV_DATE) = SASDGetValue(gSASc, lngSout, "PREVIOUS_DATE")
      aString(CONST_REQ_DESC) = SASDGetValue(gSASc, lngSout, "REQ_DESC")
      aString(CONST_PETROL_REQ_ID) = SASDGetValue(gSASc, lngSout, "PETROL_REQ_ID")
      aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
      aString(CONST_MAKE_ID) = SASDGetValue(gSASc, lngSout, "MAKE_ID")
      aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
      aString(CONST_UNIT_ID) = SASDGetValue(gSASc, lngSout, "UNIT_ID")
      aString(CONST_UNIT_CODE) = SASDGetValue(gSASc, lngSout, "UNIT_CODE")
   
      mCArray.Clear
      
      For i = 0 To lngRowCount - 1
      
         pData(CONST_SEQUENCE) = str(i + 1)
         pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))
         pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
         pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
         pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
         pData(CONST_PETROL_QUANTITY) = Format_Number(GetParam(aString(CONST_PETROL_QUANTITY), aStart(CONST_PETROL_QUANTITY), aEof(CONST_PETROL_QUANTITY)), 0, True)
         pData(CONST_PETROL_PAY_QUNT) = Format_Number(GetParam(aString(CONST_PETROL_PAY_QUNT), aStart(CONST_PETROL_PAY_QUNT), aEof(CONST_PETROL_PAY_QUNT)), 0, True)
         pData(CONST_PREV_QUANTITY) = Format_Number(GetParam(aString(CONST_PREV_QUANTITY), aStart(CONST_PREV_QUANTITY), aEof(CONST_PREV_QUANTITY)), 0, True)
         pData(CONST_PREV_DATE) = UserDateToThai(GetParam(aString(CONST_PREV_DATE), aStart(CONST_PREV_DATE), aEof(CONST_PREV_DATE)))
         pData(CONST_REQ_DESC) = GetParam(aString(CONST_REQ_DESC), aStart(CONST_REQ_DESC), aEof(CONST_REQ_DESC))
         pData(CONST_PETROL_REQ_ID) = GetParam(aString(CONST_PETROL_REQ_ID), aStart(CONST_PETROL_REQ_ID), aEof(CONST_PETROL_REQ_ID))
         pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
         pData(CONST_MAKE_ID) = GetParam(aString(CONST_MAKE_ID), aStart(CONST_MAKE_ID), aEof(CONST_MAKE_ID))
         pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
         pData(CONST_UNIT_ID) = GetParam(aString(CONST_UNIT_ID), aStart(CONST_UNIT_ID), aEof(CONST_UNIT_ID))
         pData(CONST_UNIT_CODE) = GetParam(aString(CONST_UNIT_CODE), aStart(CONST_UNIT_CODE), aEof(CONST_UNIT_CODE))
   
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      
      Next i
      
      mCGridEx.Rebind
   Else
      cboReqName.TextStamp (SASDGetValue(gSASc, lngSout, "REQUEST_NAME"))
      txtReqPos.Text = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
      cboApprReqName.TextStamp (SASDGetValue(gSASc, lngSout, "APPROVE_REQ_NAME"))
      txtApprReqPos.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_POSITION")
      cboApprPayName.TextStamp (SASDGetValue(gSASc, lngSout, "APPROVE_PAY_NAME"))
      cboReceiveName.TextStamp (SASDGetValue(gSASc, lngSout, "RECEIVE_NAME"))
      txtReceivePos.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   End If
   
   GetPetrolReq = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolReq")
   Err.Raise gErrhandler.LastErrNo, "GetPetrolReq", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolReq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   InsertPetrolReq = False
   
   strServiceName = "E7_InsPetrolReq"
   
   If chkFlagFuel.Visible Then
      If chkFlagFuel.value = Checked Then
         mFlagFuel = "Y"
      Else
         mFlagFuel = "N"
      End If
   Else
      mFlagFuel = "N"
   End If
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQ_TYPE", EncodeReqType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "CREATER_FLAG", CONST_CREATER_FLAG_STOCK) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDoc_No1.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "F103_NO", Trim$(txtDoc_No2.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "F103_DATE", DateDMY2YMD(mskDate(1).Text)) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG", Trim$(txtFromOrg.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_USER", Trim$(txtToUser.Text)) Then
      GoTo BEFORE_EXIT:
   End If
    If Not SASDAddVar(gSASc, lngSin, "REQUEST_ORG", Trim$(txtOrgName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If optReqType(2).value Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If optReqType(1).value Then
      If cboLubCar.listindex <> -1 Then
         If Not SASDAddVar(gSASc, lngSin, "CAR_ID", mCarID(cboLubCar.listindex)) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "LAST_METER", Trim$(txtLastMeter.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "CURRENT_METER", Trim$(txtCurrentMeter.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", CONST_STATUS_O) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FUEL", mFlagFuel) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_NAME", Trim$(cboReqName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_POSITION", Trim$(txtReqPos.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_NAME", Trim$(cboApprReqName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_POSITION", Trim$(txtApprReqPos.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_DATE", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_NAME", Trim$(cboApprPayName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
      If Not SASDAddVar(gSASc, lngSin, "PAY_DATE", DateDMY2YMD(mskDate(2).Text)) Then
         GoTo BEFORE_EXIT:
      End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_NAME", Trim$(cboPayName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_NAME", Trim$(cboAccountName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
      If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePos.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   

   RowCount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray.data(i, CONST_PART_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_QUANTITY", Format_Number(mCArray.data(i, CONST_PETROL_QUANTITY), 0, False), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "REQ_DESC", mCArray.data(i, CONST_REQ_DESC), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID_COUNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_SEQUENCE) = ""
   aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_PETROL_QUANTITY) = SASDGetValue(gSASc, lngSout, "PETROL_QUANTITY")
   aString(CONST_PETROL_PAY_QUNT) = SASDGetValue(gSASc, lngSout, "PETROL_PAY_QUNT")
   aString(CONST_PREV_QUANTITY) = SASDGetValue(gSASc, lngSout, "PREVIOUS_QUANTITY")
   aString(CONST_PREV_DATE) = SASDGetValue(gSASc, lngSout, "PREVIOUS_DATE")
   aString(CONST_REQ_DESC) = SASDGetValue(gSASc, lngSout, "REQ_DESC")
   aString(CONST_PETROL_REQ_ID) = SASDGetValue(gSASc, lngSout, "PETROL_REQ_ID")
   aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(CONST_MAKE_ID) = SASDGetValue(gSASc, lngSout, "MAKE_ID")
   aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(CONST_UNIT_ID) = SASDGetValue(gSASc, lngSout, "UNIT_ID")
   aString(CONST_UNIT_CODE) = SASDGetValue(gSASc, lngSout, "UNIT_CODE")

   mCArray.Clear
   
   For i = 0 To lngRowCount - 1
   
      pData(CONST_SEQUENCE) = str(i + 1)
      pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))
      pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
      pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
      pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
      pData(CONST_PETROL_QUANTITY) = GetParam(aString(CONST_PETROL_QUANTITY), aStart(CONST_PETROL_QUANTITY), aEof(CONST_PETROL_QUANTITY))
      pData(CONST_PETROL_PAY_QUNT) = GetParam(aString(CONST_PETROL_PAY_QUNT), aStart(CONST_PETROL_PAY_QUNT), aEof(CONST_PETROL_PAY_QUNT))
      pData(CONST_PREV_QUANTITY) = GetParam(aString(CONST_PREV_QUANTITY), aStart(CONST_PREV_QUANTITY), aEof(CONST_PREV_QUANTITY))
      pData(CONST_PREV_DATE) = UserDateToThai(GetParam(aString(CONST_PREV_DATE), aStart(CONST_PREV_DATE), aEof(CONST_PREV_DATE)))
      pData(CONST_REQ_DESC) = GetParam(aString(CONST_REQ_DESC), aStart(CONST_REQ_DESC), aEof(CONST_REQ_DESC))
      pData(CONST_PETROL_REQ_ID) = GetParam(aString(CONST_PETROL_REQ_ID), aStart(CONST_PETROL_REQ_ID), aEof(CONST_PETROL_REQ_ID))
      pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
      pData(CONST_MAKE_ID) = GetParam(aString(CONST_MAKE_ID), aStart(CONST_MAKE_ID), aEof(CONST_MAKE_ID))
      pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
      pData(CONST_UNIT_ID) = GetParam(aString(CONST_UNIT_ID), aStart(CONST_UNIT_ID), aEof(CONST_UNIT_ID))
      pData(CONST_UNIT_CODE) = GetParam(aString(CONST_UNIT_CODE), aStart(CONST_UNIT_CODE), aEof(CONST_UNIT_CODE))

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   
   Next i
   
   mStatus = CONST_STATUS_O
   lblStatus.Caption = GetDocStatus(mStatus)
   mDocNo = Trim$(txtDoc_No1.Text)
   
   mCGridEx.Rebind
   
   InsertPetrolReq = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolReq")
   Err.Raise gErrhandler.LastErrNo, "InsertPetrolReq", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrolReq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strStatus As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   UpdatePetrolReq = False
   
   strServiceName = "E7_UpdPetrolReq"
   
   If chkFlagFuel.Visible Then
      If chkFlagFuel.value = Checked Then
         mFlagFuel = "Y"
      Else
         mFlagFuel = "N"
      End If
   Else
      mFlagFuel = "N"
   End If
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption2) Then
      GoTo BEFORE_EXIT:
   End If
   
   Select Case mServiceOption2
      Case CONST_SERVICE_OPTION_A
         If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_ID", mPetrolReqID) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "REQ_TYPE", EncodeReqType) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "CREATER_FLAG", CONST_CREATER_FLAG_STOCK) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDoc_No1.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "F103_NO", Trim$(txtDoc_No2.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If mskDate(1).Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, lngSin, "F103_DATE", DateDMY2YMD(mskDate(1).Text)) Then
               GoTo BEFORE_EXIT:
            End If
         End If
         If Not SASDAddVar(gSASc, lngSin, "FROM_ORG", Trim$(txtFromOrg.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "TO_USER", Trim$(txtToUser.Text)) Then
            GoTo BEFORE_EXIT:
         End If
          If Not SASDAddVar(gSASc, lngSin, "REQUEST_ORG", Trim$(txtOrgName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If optReqType(2).value Then
            If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then
               GoTo BEFORE_EXIT:
            End If
         End If
         If optReqType(1).value Then
            If cboLubCar.listindex <> -1 Then
               If Not SASDAddVar(gSASc, lngSin, "CAR_ID", mCarID(cboLubCar.listindex)) Then
                  GoTo BEFORE_EXIT:
               End If
            End If
         End If
         If Not SASDAddVar(gSASc, lngSin, "LAST_METER", Trim$(txtLastMeter.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "CURRENT_METER", Trim$(txtCurrentMeter.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "STATUS", mStatus) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "FLAG_FUEL", mFlagFuel) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "REQUEST_NAME", Trim$(cboReqName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "REQUEST_POSITION", Trim$(txtReqPos.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_NAME", Trim$(cboApprReqName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_POSITION", Trim$(txtApprReqPos.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_DATE", DateDMY2YMD(mskDate(3).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_NAME", Trim$(cboApprPayName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_DATE", DateDMY2YMD(mskDate(5).Text)) Then
            GoTo BEFORE_EXIT:
         End If
'            If Not SASDAddVar(gSaSc, lngSin, "PAY_DATE", DateDMY2YMD(mskDate(2).Text)) Then
'               GoTo BEFORE_EXIT:
'            End If
         If Not SASDAddVar(gSASc, lngSin, "PAY_NAME", Trim$(cboPayName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_DATE", DateDMY2YMD(mskDate(4).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_NAME", Trim$(cboAccountName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
            If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePos.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "RECEIVE_DATE", DateDMY2YMD(mskDate(6).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
            GoTo BEFORE_EXIT:
         End If
         
      RowCount = 0
      For i = 1 To mCArray.ItemCount
            If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray.data(i, CONST_PART_ID), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_QUANTITY", Format_Number(mCArray.data(i, CONST_PETROL_QUANTITY), 0, False), RowCount) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSASc, lngSin, "REQ_DESC", mCArray.data(i, CONST_REQ_DESC), RowCount) Then GoTo BEFORE_EXIT
            RowCount = RowCount + 1
      Next i
      
      If Not SASDAddVar(gSASc, lngSin, "PART_ID_COUNT", Trim$(str(RowCount))) Then
         GoTo BEFORE_EXIT:
      End If
      
      'Call Service
      If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
         GoTo BEFORE_EXIT
      End If
   
      If Not SASDShow_Return_Update(gSASc, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
      lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
      ReDim pData(CONST_COL_COUNT - 1) As String
      ReDim aStart(CONST_COL_COUNT - 1) As Long
      ReDim aString(CONST_COL_COUNT - 1) As String
      ReDim aEof(CONST_COL_COUNT - 1) As Boolean
      
      For i = 0 To CONST_COL_COUNT - 1
         aStart(i) = 1
      Next i
      
      aString(CONST_SEQUENCE) = ""
      aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
      aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
      aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
      aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
      aString(CONST_PETROL_QUANTITY) = SASDGetValue(gSASc, lngSout, "PETROL_QUANTITY")
      aString(CONST_PETROL_PAY_QUNT) = SASDGetValue(gSASc, lngSout, "PETROL_PAY_QUNT")
      aString(CONST_PREV_QUANTITY) = SASDGetValue(gSASc, lngSout, "PREVIOUS_QUANTITY")
      aString(CONST_PREV_DATE) = SASDGetValue(gSASc, lngSout, "PREVIOUS_DATE")
      aString(CONST_REQ_DESC) = SASDGetValue(gSASc, lngSout, "REQ_DESC")
      aString(CONST_PETROL_REQ_ID) = SASDGetValue(gSASc, lngSout, "PETROL_REQ_ID")
      aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
      aString(CONST_MAKE_ID) = SASDGetValue(gSASc, lngSout, "MAKE_ID")
      aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
      aString(CONST_UNIT_ID) = SASDGetValue(gSASc, lngSout, "UNIT_ID")
      aString(CONST_UNIT_CODE) = SASDGetValue(gSASc, lngSout, "UNIT_CODE")
   
      mCArray.Clear
      
      For i = 0 To lngRowCount - 1
      
         pData(CONST_SEQUENCE) = str(i + 1)
         pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))
         pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
         pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
         pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
         pData(CONST_PETROL_QUANTITY) = GetParam(aString(CONST_PETROL_QUANTITY), aStart(CONST_PETROL_QUANTITY), aEof(CONST_PETROL_QUANTITY))
         pData(CONST_PETROL_PAY_QUNT) = GetParam(aString(CONST_PETROL_PAY_QUNT), aStart(CONST_PETROL_PAY_QUNT), aEof(CONST_PETROL_PAY_QUNT))
         pData(CONST_PREV_QUANTITY) = GetParam(aString(CONST_PREV_QUANTITY), aStart(CONST_PREV_QUANTITY), aEof(CONST_PREV_QUANTITY))
         pData(CONST_PREV_DATE) = UserDateToThai(GetParam(aString(CONST_PREV_DATE), aStart(CONST_PREV_DATE), aEof(CONST_PREV_DATE)))
         pData(CONST_REQ_DESC) = GetParam(aString(CONST_REQ_DESC), aStart(CONST_REQ_DESC), aEof(CONST_REQ_DESC))
         pData(CONST_PETROL_REQ_ID) = GetParam(aString(CONST_PETROL_REQ_ID), aStart(CONST_PETROL_REQ_ID), aEof(CONST_PETROL_REQ_ID))
         pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
         pData(CONST_MAKE_ID) = GetParam(aString(CONST_MAKE_ID), aStart(CONST_MAKE_ID), aEof(CONST_MAKE_ID))
         pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
         pData(CONST_UNIT_ID) = GetParam(aString(CONST_UNIT_ID), aStart(CONST_UNIT_ID), aEof(CONST_UNIT_ID))
         pData(CONST_UNIT_CODE) = GetParam(aString(CONST_UNIT_CODE), aStart(CONST_UNIT_CODE), aEof(CONST_UNIT_CODE))
   
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      
      Next i
      
      mCGridEx.Rebind
      
   Case CONST_SERVICE_OPTION_S
      If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_ID", mPetrolReqID) Then
         GoTo BEFORE_EXIT:
      End If
      
      Select Case mStatus
         Case CONST_STATUS_O
            strStatus = CONST_STATUS_S
         Case CONST_STATUS_S
            strStatus = CONST_STATUS_O
      End Select
      
      If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
         GoTo BEFORE_EXIT:
      End If
         
         'Call Service
      If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
         GoTo BEFORE_EXIT
      End If
   
      If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg) Then
         GoTo BEFORE_EXIT
      End If
      
      If lngRetCode <> RET_OK Then
         GoTo BEFORE_EXIT
      End If
      
      mStatus = strStatus
      lblStatus.Caption = GetDocStatus(mStatus)
      Call SetLocalMode
         
   End Select
   
   mDocNo = Trim$(txtDoc_No1.Text)
   UpdatePetrolReq = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolReq")
   Err.Raise gErrhandler.LastErrNo, "UpdatePetrolReq", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolReq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long

   DeletePetrolReq = False
   
   strServiceName = "E7_DelPetrolReq"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_ID", mPetrolReqID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", mStatus) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Delete(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolReq = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolReq")
   Err.Raise gErrhandler.LastErrNo, "DeletePetrolReq", gErrhandler.LastErrMsg
End Function

Private Function GetEquip(Optional ByVal sOption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetEquip = False
   
   strServiceName = "E4_GetRepairReqEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", 4) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(mskMachineNo.Text, False)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   txtMachineDesc.Text = SASDGetValue(gSASc, lngSout, "EN_TYPE_NAME")
   
   GetEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquip")
   Err.Raise gErrhandler.LastErrNo, "GetEquip", gErrhandler.LastErrMsg
End Function

Private Function ApprovePetrolReq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   ApprovePetrolReq = False
   
   strServiceName = "E7_ApprovePetrolReq"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption2) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_ID", mPetrolReqID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_DATE", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_NAME", Trim$(cboPayName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "F103_NO", Trim$(txtDoc_No2.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "F103_DATE", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_NAME", Trim$(cboApprPayName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_NAME", Trim$(cboAccountName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePos.Text)) Then
      GoTo BEFORE_EXIT:
   End If
    If Not SASDAddVar(gSASc, lngSin, "RECEIVE_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg)
   
   If lngRetCode = RET_STOCK_NOT_ENOUGH Then
      Dim frm As frmEMSS752
      Set frm = New frmEMSS752
      
      Load frm
      Call frm.Init(lngSout)
      frm.show vbModal
      
      Set frm = Nothing
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   ApprovePetrolReq = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprovePetrolReq")
   Err.Raise gErrhandler.LastErrNo, "ApprovePetrolReq", gErrhandler.LastErrMsg
End Function

Private Function CancelPetrolReq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   CancelPetrolReq = False
   
   strServiceName = "E7_CancelPetrolReq"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_ID", mPetrolReqID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg)
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   CancelPetrolReq = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelPetrolReq")
   Err.Raise gErrhandler.LastErrNo, "CancelPetrolReq", gErrhandler.LastErrMsg
End Function

Private Function CheckPart() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   CheckPart = False
   
   strServiceName = "E7_CheckPart"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID", mPartID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "QUANTITY", Format_Number(txtAmount.Text, 0, False)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

'   If Not SASDShow_Return_Update(gSASc, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If
   
   Call SASDShow_Return_Update(gSASc, lngSout)
   
   CheckPart = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CheckPart")
   Err.Raise gErrhandler.LastErrNo, "CheckPart", gErrhandler.LastErrMsg
End Function

Private Sub DisableControl(flag As Boolean)
On Error GoTo ErrHandle
   
   Select Case flag
      Case True
         txtDoc_No1.Enabled = False
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboLubCar.Enabled = False
         mskDate(1).Enabled = False
         txtLastMeter.Enabled = False
         txtCurrentMeter.Enabled = False
         txtFromOrg.Enabled = False
         txtToUser.Enabled = False
         txtOrgName.Enabled = False
         txtRemark.Enabled = False
         
         txtMakeCode.Enabled = False
         txtPartCode.Enabled = False
         txtAmount.Enabled = False
         txtReqDesc.Enabled = False
         
         cmdAdd.Visible = False
         cmdSearch.Visible = False
         cmdUpdateDoc(0).Visible = False
         cmdUpdateDoc(1).Visible = False
         
      Case False
         txtDoc_No1.Enabled = True
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         cboLubCar.Enabled = True
         mskDate(1).Enabled = True
         txtLastMeter.Enabled = True
         txtCurrentMeter.Enabled = True
         txtFromOrg.Enabled = True
         txtToUser.Enabled = True
         txtOrgName.Enabled = True
         txtRemark.Enabled = True
         
         txtMakeCode.Enabled = True
         txtPartCode.Enabled = True
         txtAmount.Enabled = True
         txtReqDesc.Enabled = True
         
         cmdAdd.Visible = True
         cmdSearch.Visible = True
         cmdUpdateDoc(0).Visible = True
         cmdUpdateDoc(1).Visible = True
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableControl")
   Err.Raise gErrhandler.LastErrNo, "DisableControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim blnTrue As Boolean
   Dim obj As control
   
   lblF103No.ForeColor = CONST_TEXT_BLACK
   lblF103Date.ForeColor = CONST_TEXT_BLACK
   
   'Main Mode
   Select Case mMainMode
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
            
         txtDoc_No1.Enabled = True
         cmdUpdateDoc(0).Visible = False
         cmdUpdateDoc(1).Visible = False
         
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDoc_No1.Enabled = True
         cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
         
         fraReq.ForeColor = CONST_TEXT_BLACK
         fraPay.ForeColor = CONST_TEXT_BLUE
         fraAccount.ForeColor = CONST_TEXT_BLUE
         fraApprPay.ForeColor = CONST_TEXT_BLUE
         fraReceive.ForeColor = CONST_TEXT_BLUE
         
         Select Case mCreaterFlag
            Case CONST_CREATER_FLAG_LUBRICATE
               Select Case mStatus
                  Case CONST_STATUS_S
                     cmdUpdateDoc(0).Visible = True
                     cmdUpdateDoc(1).Visible = False
                     cmdUpdateDoc(0).Enabled = cBoolTag(cmdUpdateDoc(0).tag)
                     
                     cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
                     
                  Case CONST_STATUS_C
                     cmdUpdateDoc(0).Visible = False
                     cmdUpdateDoc(1).Visible = True
                     cmdUpdateDoc(1).Enabled = cBoolTag(cmdUpdateDoc(1).tag)
                     
                     cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
                     
                  Case Else
                     cmdUpdateDoc(0).Visible = True
                     cmdUpdateDoc(1).Visible = False
                     cmdUpdateDoc(0).Enabled = False
                     
                     cmdEdit.Enabled = False
                     
               End Select
               
               cmdDelete.Enabled = False
               
            Case CONST_CREATER_FLAG_STOCK
               Select Case mStatus
                  Case CONST_STATUS_O
                     cmdUpdateDoc(0).Visible = True
                     cmdUpdateDoc(1).Visible = False
                     cmdUpdateDoc(0).Enabled = cBoolTag(cmdUpdateDoc(0).tag)
                     
                     cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
                     cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
                     
                  Case CONST_STATUS_C
                     cmdUpdateDoc(0).Visible = False
                     cmdUpdateDoc(1).Visible = True
                     cmdUpdateDoc(1).Enabled = cBoolTag(cmdUpdateDoc(1).tag)
                     
                     cmdEdit.Enabled = False
                     cmdDelete.Enabled = False
                     
                  Case Else
                     cmdUpdateDoc(0).Visible = True
                     cmdUpdateDoc(1).Visible = False
                     cmdUpdateDoc(0).Enabled = False
                     
                     cmdEdit.Enabled = False
                     cmdDelete.Enabled = False
                     
               End Select
         End Select
         
         
      Case Add
         If mFlagNoneLubCar Then
            If optReqType(1).value Then
               blnTrue = False
            Else
               blnTrue = True
            End If
            cboLubCar.Enabled = False
         Else
            blnTrue = True
            cboLubCar.Enabled = True
         End If
         
         cmdUpdateDoc(0).Visible = False
         cmdUpdateDoc(1).Visible = False
         
         optReqType(0).Enabled = True
         optReqType(1).Enabled = True
         optReqType(2).Enabled = True
         chkFlagFuel.Enabled = True
         txtDoc_No1.Enabled = blnTrue
         cmdDocNo.Enabled = False
         mskDate(0).Enabled = blnTrue
         cmdDate(0).Enabled = blnTrue
         mskMachineNo.Enabled = blnTrue
         cmdMachine.Enabled = blnTrue
         txtDoc_No2.Enabled = blnTrue
         mskDate(1).Enabled = blnTrue
         cmdDate(1).Enabled = blnTrue
         txtLastMeter.Enabled = blnTrue
         txtCurrentMeter.Enabled = blnTrue
         txtFromOrg.Enabled = blnTrue
         txtToUser.Enabled = blnTrue
         txtOrgName.Enabled = blnTrue
         txtRemark.Enabled = blnTrue
         
         fraReq.ForeColor = CONST_TEXT_BLUE
         fraPay.ForeColor = CONST_TEXT_BLACK
         fraAccount.ForeColor = CONST_TEXT_BLACK
         fraApprPay.ForeColor = CONST_TEXT_BLACK
         fraReceive.ForeColor = CONST_TEXT_BLACK
         
         cboReqName.Enabled = blnTrue
         txtReqPos.Enabled = blnTrue
         mskDate(2).Enabled = False
         cmdDate(2).Enabled = False
         cboPayName.Enabled = blnTrue
         cboApprReqName.Enabled = blnTrue
         txtApprReqPos.Enabled = blnTrue
         mskDate(3).Enabled = blnTrue
         cmdDate(3).Enabled = blnTrue
         mskDate(4).Enabled = blnTrue
         cmdDate(4).Enabled = blnTrue
         cboAccountName.Enabled = blnTrue
         cboApprPayName.Enabled = blnTrue
         mskDate(5).Enabled = blnTrue
         cmdDate(5).Enabled = blnTrue
         mskDate(6).Enabled = blnTrue
         cmdDate(6).Enabled = blnTrue
         cboReceiveName.Enabled = blnTrue
         txtReceivePos.Enabled = blnTrue
         
      Case Edit
         If Not mFlagApproveMode Then
            If mFlagNoneLubCar Then
               If optReqType(1).value Then
                  blnTrue = False
               Else
                  blnTrue = True
               End If
               cboLubCar.Enabled = False
            Else
               blnTrue = True
               cboLubCar.Enabled = True
            End If
            
            cmdUpdateDoc(0).Visible = False
            cmdUpdateDoc(1).Visible = False
            
            optReqType(0).Enabled = False
            optReqType(1).Enabled = False
            optReqType(2).Enabled = False
            chkFlagFuel.Enabled = False
            
            If mCreaterFlag = CONST_CREATER_FLAG_LUBRICATE Then
               Select Case mStatus
                  Case CONST_STATUS_O
                     txtDoc_No1.Enabled = False
                     cmdDocNo.Enabled = False
                     mskDate(0).Enabled = False
                     cmdDate(0).Enabled = False
                     mskMachineNo.Enabled = False
                     cmdMachine.Enabled = False
                     txtLastMeter.Enabled = False
                     txtCurrentMeter.Enabled = False
                     txtFromOrg.Enabled = False
                     txtToUser.Enabled = False
                     txtOrgName.Enabled = False
                     txtRemark.Enabled = False
                     
                     fraReq.ForeColor = CONST_TEXT_BLUE
                     fraPay.ForeColor = CONST_TEXT_BLACK
                     fraAccount.ForeColor = CONST_TEXT_BLACK
                     fraApprPay.ForeColor = CONST_TEXT_BLACK
                     fraReceive.ForeColor = CONST_TEXT_BLACK
                     
                     cboReqName.Enabled = False
                     txtReqPos.Enabled = False
                     mskDate(2).Enabled = False
                     cmdDate(2).Enabled = False
                     cboPayName.Enabled = False
                     cboApprReqName.Enabled = False
                     txtApprReqPos.Enabled = False
                     mskDate(3).Enabled = False
                     cmdDate(3).Enabled = False
                     mskDate(4).Enabled = False
                     cmdDate(4).Enabled = False
                     cboAccountName.Enabled = False
                     cboApprPayName.Enabled = False
                     mskDate(5).Enabled = False
                     cmdDate(5).Enabled = False
                     mskDate(6).Enabled = False
                     cmdDate(6).Enabled = False
                     cboReceiveName.Enabled = False
                     txtReceivePos.Enabled = False
                  
                  Case CONST_STATUS_S
                     txtDoc_No1.Enabled = False
                     cmdDocNo.Enabled = False
                     mskDate(0).Enabled = False
                     cmdDate(0).Enabled = False
                     mskMachineNo.Enabled = False
                     cmdMachine.Enabled = False
                     txtDoc_No2.Enabled = blnTrue
                     mskDate(1).Enabled = blnTrue
                     cmdDate(1).Enabled = blnTrue
                     txtLastMeter.Enabled = False
                     txtCurrentMeter.Enabled = False
                     txtFromOrg.Enabled = False
                     txtToUser.Enabled = False
                     txtOrgName.Enabled = False
                     txtRemark.Enabled = blnTrue
                     
                     fraReq.ForeColor = CONST_TEXT_BLUE
                     fraPay.ForeColor = CONST_TEXT_BLACK
                     fraAccount.ForeColor = CONST_TEXT_BLACK
                     fraApprPay.ForeColor = CONST_TEXT_BLACK
                     fraReceive.ForeColor = CONST_TEXT_BLACK
                     
                     cboReqName.Enabled = blnTrue
                     txtReqPos.Enabled = blnTrue
                     mskDate(2).Enabled = False
                     cmdDate(2).Enabled = False
                     cboPayName.Enabled = blnTrue
                     cboApprReqName.Enabled = blnTrue
                     txtApprReqPos.Enabled = blnTrue
                     mskDate(3).Enabled = blnTrue
                     cmdDate(3).Enabled = blnTrue
                     mskDate(4).Enabled = blnTrue
                     cmdDate(4).Enabled = blnTrue
                     cboAccountName.Enabled = blnTrue
                     cboApprPayName.Enabled = blnTrue
                     mskDate(5).Enabled = blnTrue
                     cmdDate(5).Enabled = blnTrue
                     mskDate(6).Enabled = blnTrue
                     cmdDate(6).Enabled = blnTrue
                     cboReceiveName.Enabled = blnTrue
                     txtReceivePos.Enabled = blnTrue
                     
                  Case Else
                     txtDoc_No1.Enabled = False
                     cmdDocNo.Enabled = False
                     mskDate(0).Enabled = False
                     cmdDate(0).Enabled = False
                     mskMachineNo.Enabled = False
                     cmdMachine.Enabled = False
                     txtLastMeter.Enabled = False
                     txtCurrentMeter.Enabled = False
                     txtFromOrg.Enabled = False
                     txtToUser.Enabled = False
                     txtOrgName.Enabled = False
                     txtRemark.Enabled = False
                     
                     fraReq.ForeColor = CONST_TEXT_BLUE
                     fraPay.ForeColor = CONST_TEXT_BLACK
                     fraAccount.ForeColor = CONST_TEXT_BLACK
                     fraApprPay.ForeColor = CONST_TEXT_BLACK
                     fraReceive.ForeColor = CONST_TEXT_BLACK
                     
                     cboReqName.Enabled = False
                     txtReqPos.Enabled = False
                     mskDate(2).Enabled = False
                     cmdDate(2).Enabled = False
                     cboPayName.Enabled = False
                     cboApprReqName.Enabled = False
                     txtApprReqPos.Enabled = False
                     mskDate(3).Enabled = False
                     cmdDate(3).Enabled = False
                     mskDate(4).Enabled = False
                     cmdDate(4).Enabled = False
                     cboAccountName.Enabled = False
                     cboApprPayName.Enabled = False
                     mskDate(5).Enabled = False
                     cmdDate(5).Enabled = False
                     mskDate(6).Enabled = False
                     cmdDate(6).Enabled = False
                     cboReceiveName.Enabled = False
                     txtReceivePos.Enabled = False
                     
               End Select
               
            ElseIf mCreaterFlag = CONST_CREATER_FLAG_STOCK Then
               Select Case mStatus
                  Case CONST_STATUS_O
                     txtDoc_No1.Enabled = blnTrue
                     cmdDocNo.Enabled = blnTrue And cBoolTag(cmdDocNo.tag)
                     mskDate(0).Enabled = blnTrue
                     cmdDate(0).Enabled = blnTrue
                     mskMachineNo.Enabled = blnTrue
                     cmdMachine.Enabled = blnTrue
                     txtDoc_No2.Enabled = blnTrue
                     mskDate(1).Enabled = blnTrue
                     cmdDate(1).Enabled = blnTrue
                     txtLastMeter.Enabled = blnTrue
                     txtCurrentMeter.Enabled = blnTrue
                     txtFromOrg.Enabled = blnTrue
                     txtToUser.Enabled = blnTrue
                     txtOrgName.Enabled = blnTrue
                     txtRemark.Enabled = blnTrue
                     
                     fraReq.ForeColor = CONST_TEXT_BLUE
                     fraPay.ForeColor = CONST_TEXT_BLACK
                     fraAccount.ForeColor = CONST_TEXT_BLACK
                     fraApprPay.ForeColor = CONST_TEXT_BLACK
                     fraReceive.ForeColor = CONST_TEXT_BLACK
                     
                     cboReqName.Enabled = blnTrue
                     txtReqPos.Enabled = blnTrue
                     mskDate(2).Enabled = False
                     cmdDate(2).Enabled = False
                     cboPayName.Enabled = blnTrue
                     cboApprReqName.Enabled = blnTrue
                     txtApprReqPos.Enabled = blnTrue
                     mskDate(3).Enabled = blnTrue
                     cmdDate(3).Enabled = blnTrue
                     mskDate(4).Enabled = blnTrue
                     cmdDate(4).Enabled = blnTrue
                     cboAccountName.Enabled = blnTrue
                     cboApprPayName.Enabled = blnTrue
                     mskDate(5).Enabled = blnTrue
                     cmdDate(5).Enabled = blnTrue
                     mskDate(6).Enabled = blnTrue
                     cmdDate(6).Enabled = blnTrue
                     cboReceiveName.Enabled = blnTrue
                     txtReceivePos.Enabled = blnTrue
                     
                  Case CONST_STATUS_C
                     txtDoc_No1.Enabled = False
                     cmdDocNo.Enabled = False
                     mskDate(0).Enabled = False
                     cmdDate(0).Enabled = False
                     mskMachineNo.Enabled = False
                     cmdMachine.Enabled = False
                     txtLastMeter.Enabled = False
                     txtCurrentMeter.Enabled = False
                     txtFromOrg.Enabled = False
                     txtToUser.Enabled = False
                     txtOrgName.Enabled = False
                     txtRemark.Enabled = False
                     
                     fraReq.ForeColor = CONST_TEXT_BLUE
                     fraPay.ForeColor = CONST_TEXT_BLACK
                     fraAccount.ForeColor = CONST_TEXT_BLACK
                     fraApprPay.ForeColor = CONST_TEXT_BLACK
                     fraReceive.ForeColor = CONST_TEXT_BLACK
                     
                     cboReqName.Enabled = False
                     txtReqPos.Enabled = False
                     mskDate(2).Enabled = False
                     cmdDate(2).Enabled = False
                     cboPayName.Enabled = False
                     cboApprReqName.Enabled = False
                     txtApprReqPos.Enabled = False
                     mskDate(3).Enabled = False
                     cmdDate(3).Enabled = False
                     mskDate(4).Enabled = False
                     cmdDate(4).Enabled = False
                     cboAccountName.Enabled = False
                     cboApprPayName.Enabled = False
                     mskDate(5).Enabled = False
                     cmdDate(5).Enabled = False
                     mskDate(6).Enabled = False
                     cmdDate(6).Enabled = False
                     cboReceiveName.Enabled = False
                     txtReceivePos.Enabled = False
               End Select
            End If
      Else
         cmdEdit.Visible = False
         cmdUpdateDoc(0).Enabled = False
         
         SmartTab1.Selected(1) = True
         
         txtDoc_No1.Enabled = False
         cmdDocNo.Enabled = False
         lblF103No.ForeColor = CONST_TEXT_BLUE
         lblF103Date.ForeColor = CONST_TEXT_BLUE
         txtDoc_No2.Enabled = True
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         mskDate(2).Enabled = True
         cmdDate(2).Enabled = True
         cboPayName.Enabled = True
         mskDate(4).Enabled = True
         cmdDate(4).Enabled = True
         cboAccountName.Enabled = True
         cboApprPayName.Enabled = True
         mskDate(5).Enabled = True
         cmdDate(5).Enabled = True
         mskDate(6).Enabled = True
         cmdDate(6).Enabled = True
         cboReceiveName.Enabled = True
         txtReceivePos.Enabled = True
         
         Me.Enabled = True
         If mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
      End If
      
   End Select
   
   'Sub Mode
   Select Case mSubMode
      Case Initial
         grdData.Enabled = True
      
         cmdAdd2.Visible = False
         cmdEdit2.Visible = False
         cmdDelete2.Visible = False
         cmdSave2.Visible = False
         cmdCancel2.Visible = False
         
         lblMake.ForeColor = CONST_TEXT_BLACK
         txtMakeCode.Enabled = False
         cmdMake.Enabled = False
         lblPart.ForeColor = CONST_TEXT_BLACK
         txtPartCode.Enabled = False
         cmdPart.Enabled = False
         lblAmount.ForeColor = CONST_TEXT_BLACK
         txtAmount.Enabled = False
         txtReqDesc.Enabled = False
      
      Case Ready
         grdData.Enabled = True
         
         cmdAdd2.Enabled = True
         cmdEdit2.Enabled = True
         cmdDelete2.Enabled = True
         
         Select Case mStatus
            Case CONST_STATUS_O, ""
               cmdAdd2.Visible = True
               cmdEdit2.Visible = True
               cmdDelete2.Visible = True
               
               
            Case Else
               cmdAdd2.Visible = False
               cmdEdit2.Visible = False
               cmdDelete2.Visible = False
            
         End Select
         
         If mCArray.ItemCount > 0 Then
            cmdAdd2.Enabled = True
            cmdEdit2.Enabled = True
            cmdDelete2.Enabled = True
         ElseIf mFlagNoneLubCar And optReqType(1).value Then     'กรณีที่ไม่มีรถบริการ
            cmdAdd2.Enabled = False
            cmdEdit2.Enabled = False
            cmdDelete2.Enabled = False
         Else
            cmdAdd2.Enabled = True
            cmdEdit2.Enabled = False
            cmdDelete2.Enabled = False
         End If
         
         cmdSave2.Visible = False
         cmdCancel2.Visible = False
            
         Select Case mStatus
            Case CONST_STATUS_O, ""
               If mCArray.ItemCount > 0 Then
                  lblMake.ForeColor = CONST_TEXT_BLUE
                  txtMakeCode.Enabled = True
                  cmdMake.Enabled = True
                  lblPart.ForeColor = CONST_TEXT_BLUE
                  txtPartCode.Enabled = True
                  cmdPart.Enabled = True
                  lblAmount.ForeColor = CONST_TEXT_BLUE
                  txtAmount.Enabled = True
                  txtReqDesc.Enabled = True
               Else
                  lblMake.ForeColor = CONST_TEXT_BLACK
                  txtMakeCode.Enabled = False
                  cmdMake.Enabled = False
                  lblPart.ForeColor = CONST_TEXT_BLACK
                  txtPartCode.Enabled = False
                  cmdPart.Enabled = False
                  lblAmount.ForeColor = CONST_TEXT_BLACK
                  txtAmount.Enabled = False
                  txtReqDesc.Enabled = False
               End If
               
            Case Else
               lblMake.ForeColor = CONST_TEXT_BLACK
               txtMakeCode.Enabled = False
               cmdMake.Enabled = False
               lblPart.ForeColor = CONST_TEXT_BLACK
               txtPartCode.Enabled = False
               cmdPart.Enabled = False
               lblAmount.ForeColor = CONST_TEXT_BLACK
               txtAmount.Enabled = False
               txtReqDesc.Enabled = False
               
         End Select
         
      
      Case Add
         grdData.Enabled = False
         
         cmdAdd2.Visible = False
         cmdEdit2.Visible = False
         cmdDelete2.Visible = False
         cmdSave2.Visible = True
         cmdSave2.Enabled = True
         cmdCancel2.Visible = True
         cmdCancel2.Enabled = True
         
         lblMake.ForeColor = CONST_TEXT_BLUE
         txtMakeCode.Enabled = True
         cmdMake.Enabled = True
         lblPart.ForeColor = CONST_TEXT_BLUE
         txtPartCode.Enabled = True
         cmdPart.Enabled = True
         lblAmount.ForeColor = CONST_TEXT_BLUE
         txtAmount.Enabled = True
         txtReqDesc.Enabled = True
      
   End Select
   
'   If mCreaterFlag = CONST_CREATER_FLAG_LUBRICATE Then
'      txtDoc_No2.Enabled = False
'      mskDate(1).Enabled = False
'      cmdDate(1).Enabled = False
'      mskDate(2).Enabled = False
'      cmdDate(2).Enabled = False
'      cboPayName.Enabled = False
'   ElseIf mCreaterFlag = CONST_CREATER_FLAG_STOCK Then
'      txtDoc_No2.Enabled = True
'      mskDate(1).Enabled = True
'      cmdDate(1).Enabled = True
'      mskDate(2).Enabled = True
'      cmdDate(2).Enabled = True
'      cboPayName.Enabled = True
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMainData(Optional ByVal clearOption As String)
On Error GoTo ErrHandle
   
   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If clearOption <> "1" Then
            obj.Text = ""
         Else
            If obj.name <> "txtDoc_No1" Then
               obj.Text = ""
            End If
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = "mskMachineNo" Then
            If obj.Mask = gConstMachineMask8 Then
               obj.Text = gConstMachineFormat8
            ElseIf obj.Mask = gConstMachineMask9 Then
               obj.Text = gConstMachineFormat9
            End If
         Else
            obj.Text = gConstMskDate
         End If
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next obj
   
   chkFlagFuel.value = Unchecked
   optReqType(0).value = True
   
   mStatus = ""
   lblStatus.Caption = GetDocStatus()
   lblCreaterFlag.Caption = GetCreaterFlag()
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle
   
   mMakeID = ""
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   mPartID = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtAmount.Text = ""
   txtUnit.Text = ""
   txtReqDesc.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function EncodeReqType() As String
On Error GoTo ErrHandle

   If optReqType(0).value Then
      'เบิกเข้าหน่วยบริการฯ
      EncodeReqType = CONST_REQ_TYPE_L
   ElseIf optReqType(1).value Then
      'เบิกเข้ารถบริการฯ
      EncodeReqType = CONST_REQ_TYPE_C
   ElseIf optReqType(2).value Then
      'เบิกลงเครื่องจักรกล
      EncodeReqType = CONST_REQ_TYPE_E
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReqType")
   Err.Raise gErrhandler.LastErrNo, "EncodeReqType", gErrhandler.LastErrMsg
End Function

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   ValidateMainData = False
   
   If optReqType(1).value And mFlagNoneLubCar Then
      MsgBox "ไม่สามารถทำใบสั่งจ่ายน้ำมันสำหรับหน่วยงานที่ไม่มีรถบริการหล่อลื่นได้", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
  If Len(Trim$(txtDoc_No1.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ใบขอเบิกเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDoc_No1.Enabled Then
         txtDoc_No1.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่เอกสาร", True) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mFlagApproveMode Then
      If Len(Trim$(txtDoc_No2.Text)) > 0 Or mskDate(1).Text <> gConstMskDate Then
         If Not ValidateMaskedDate(mskDate(1), "วันที่ พ.1-03", True) Then
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(1).Text <> gConstMskDate Then
            If DateCompare(mskDate(0).Text, mskDate(1).Text) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ พ.1-03", " วันที่ต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate(1).Enabled Then
                  mskDate(1).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      
   Else
      If Len(txtDoc_No2.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "เลขที่ พ.1-03"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtDoc_No2.Enabled Then
            txtDoc_No2.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateMaskedDate(mskDate(1), "วันที่ พ.1-03", True) Then
         GoTo BEFORE_EXIT
      End If
      
      If mskDate(1).Text <> gConstMskDate Then
         If DateCompare(mskDate(0).Text, mskDate(1).Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่ พ.1-03", " วันที่ต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Len(Trim$(txtFromOrg.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtFromOrg.Enabled Then
         txtFromOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtToUser.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtToUser.Enabled Then
         txtToUser.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optReqType(1).value Then
      If cboLubCar.listindex = -1 Then
         MsgBox GetMsg(Missing_Data, "รถบริการหล่อลื่น"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboLubCar.Enabled Then
            cboLubCar.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf optReqType(2).value Then
      If Len(mDOH_ID) = 0 Then
         MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_MskMachine(mskMachineNo, False, "หมายเลขเครื่องจักรกล") Then
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Missing_Data, "รายการสั่งจ่ายน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      If grdData.Enabled Then
         grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboReqName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อผู้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If cboReqName.Enabled Then
         cboReqName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtReqPos.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If txtReqPos.Enabled Then
         txtReqPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่ (จ่ายเมื่อ)", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(2).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
      If DateCompare(mskDate(1).Text, mskDate(2).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ (จ่ายเมื่อ)", " วันที่ต้องไม่น้อยกว่าวันที่พ.1-03"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(2) = True
         If mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(cboApprReqName.Text)) > 0 Or Len(Trim$(txtApprReqPos.Text)) > 0 Then
      If Len(Trim$(cboApprReqName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้อนุมัติให้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If cboApprReqName.Enabled Then
            cboApprReqName.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(txtApprReqPos.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติให้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If txtApprReqPos.Enabled Then
            txtApprReqPos.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(3), "วันที่ (ผู้อนุมัติให้เบิก)", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(3).Text <> gConstMskDate Then
      If DateCompare(mskDate(0).Text, mskDate(3).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ (ผู้อนุมัติให้เบิก)", " วันที่ต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskDate(3).Enabled Then
            mskDate(3).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not mFlagApproveMode Then
      If Not ValidateMaskedDate(mskDate(4), "วันที่ (ลงบัญชีพัสดุเมื่อ)", False, 1) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not ValidateMaskedDate(mskDate(4), "วันที่ (ลงบัญชีพัสดุเมื่อ)", True, 1) Then
         GoTo BEFORE_EXIT
      End If
      
      If Len(cboAccountName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "บัญชีพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If cboAccountName.Enabled Then
            cboAccountName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(4).Text <> gConstMskDate Then
      If DateCompare(mskDate(0).Text, mskDate(4).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ (ลงบัญชีพัสดุเมื่อ)", " วันที่ต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskDate(4).Enabled Then
            mskDate(4).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not mFlagApproveMode Then
      If Not ValidateMaskedDate(mskDate(5), "วันที่ (จ่ายได้)", False, 1) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(cboApprPayName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "หัวหน้าพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If cboApprPayName.Enabled Then
            cboApprPayName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateMaskedDate(mskDate(5), "วันที่ (จ่ายได้)", True, 1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(5).Text <> gConstMskDate Then
      If DateCompare(mskDate(0).Text, mskDate(5).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ (จ่ายได้)", " วันที่ต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskDate(5).Enabled Then
            mskDate(5).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not mFlagApproveMode Then
      If Not ValidateMaskedDate(mskDate(6), "วันที่ (รับของเมื่อ)", False, 1) Then
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(cboReceiveName.Text)) > 0 Or Len(Trim$(txtReceivePos.Text)) > 0 Then
         If Len(Trim$(cboReceiveName.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้รับของ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(1) = True
            If cboReceiveName.Enabled Then
               cboReceiveName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Len(Trim$(txtReceivePos.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รับของ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(1) = True
            If txtReceivePos.Enabled Then
               txtReceivePos.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
   Else
      If Not ValidateMaskedDate(mskDate(6), "วันที่ (รับของเมื่อ)", True, 1) Then
         GoTo BEFORE_EXIT
      End If
      
      If Len(cboReceiveName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้รับของ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If cboReceiveName.Enabled Then
            cboReceiveName.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(txtReceivePos.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รับของ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If txtReceivePos.Enabled Then
            txtReceivePos.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(6).Text <> gConstMskDate And mskDate(2).Text <> gConstMskDate Then
      If DateCompare(mskDate(2).Text, mskDate(6).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ (รับของเมื่อ)", " วันที่ต้องไม่น้อยกว่าวันที่ (จ่ายเมื่อ)"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskDate(6).Enabled Then
            mskDate(6).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   'Validate Officer
   Call cls.AddCombo(cboReqName, False)
   Call cls.AddCombo(cboApprReqName, False)
   Call cls.AddCombo(cboApprPayName, False)
   Call cls.AddCombo(cboPayName, False)
   Call cls.AddCombo(cboAccountName, False)
   Call cls.AddCombo(cboReceiveName, False)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData(Optional ByVal isUpdate As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   ValidateSubData = False
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่เอกสาร") Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mMakeID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mPartID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtAmount.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtAmount.Enabled Then
         txtAmount.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Trim$(txtAmount.Text)) = 0 Then
      txtAmount.Text = Format_Number(txtAmount.Text, 0, True)
      MsgBox GetMsg(Invalid_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not isUpdate Then
      For i = 1 To mCArray.ItemCount
         If mPartID = mCArray(i, CONST_PART_ID) Then
            MsgBox GetMsg(Invalid_Data, "หมายเลขพัสดุ", "  มีหมายเลขพัสดุนี้อยู่ในรายการแล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      If mPartID <> mCArray(grdData.row, CONST_PART_ID) Then
         For i = 1 To mCArray.ItemCount
            If mPartID = mCArray(i, CONST_PART_ID) Then
               MsgBox GetMsg(Invalid_Data, "หมายเลขพัสดุ", "  มีหมายเลขพัสดุนี้อยู่ในรายการแล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
               GoTo BEFORE_EXIT
            End If
         Next i
      End If
   End If
      
   ValidateSubData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function ValidateApprove() As Boolean
On Error GoTo ErrHandle
   
   ValidateApprove = False
   
   If Len(Trim$(txtDoc_No2.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "พ.1-03 เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDoc_No2.Enabled Then
         txtDoc_No2.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่ พ.1-03", True) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่จ่าย", True, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboPayName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, " คลังพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboPayName.Enabled Then
         cboPayName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateApprove = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprove")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprove", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True, Optional ByVal smartTabIndex As Integer) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name) Then
      Me.Enabled = True
      If smartTabIndex >= 0 Then SmartTab1.Selected(smartTabIndex) = True
      If obj.Enabled And obj.Visible Then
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

Private Function GetDocStatus(Optional Status As String = "") As String
On Error GoTo ErrHandle

   Select Case Status
      Case CONST_STATUS_O
         GetDocStatus = "สถานะ - จัดทำเอกสาร"
      Case CONST_STATUS_S
         GetDocStatus = "สถานะ - ส่งเบิกคลัง"
      Case CONST_STATUS_C
         GetDocStatus = "สถานะ - จ่ายแล้ว"
      Case CONST_STATUS_R
         GetDocStatus = "สถานะ - รับเข้าหน่วย/รถบริการหล่อลื่นแล้ว"
      Case Else
         GetDocStatus = "สถานะ -"
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "GetDocStatus", gErrhandler.LastErrMsg
End Function

Private Function GetCreaterFlag(Optional cFlag As String = "") As String
On Error GoTo ErrHandle
   
   Select Case cFlag
      Case CONST_CREATER_FLAG_LUBRICATE
         GetCreaterFlag = "ผู้จัดทำเอกสาร - หล่อลื่น"
         
      Case CONST_CREATER_FLAG_STOCK
         GetCreaterFlag = "ผู้จัดทำเอกสาร - คลังพัสดุ"
      
      Case Else
         GetCreaterFlag = "ผู้จัดทำเอกสาร -"
      
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCreaterFlag")
   Err.Raise gErrhandler.LastErrNo, "GetCreaterFlag", gErrhandler.LastErrMsg
End Function

