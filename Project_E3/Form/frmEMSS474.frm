VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS474 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS474.frx":0000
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
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "Dummy2"
      Height          =   335
      Left            =   7410
      TabIndex        =   88
      Top             =   6810
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "Dummy1"
      Height          =   335
      Left            =   7110
      TabIndex        =   87
      Top             =   6630
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ส่งคลังพัสดุ"
      Height          =   335
      Left            =   5820
      TabIndex        =   79
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdF104 
      Caption         =   "ใบเบิก"
      Height          =   335
      Left            =   8280
      TabIndex        =   59
      Top             =   6600
      Visible         =   0   'False
      Width           =   1100
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   11655
      Begin VB.Frame fra1 
         BackColor       =   &H00E8EFE0&
         Height          =   4050
         Left            =   90
         TabIndex        =   14
         Top             =   1950
         Width           =   11445
         Begin VB.CommandButton cmdDeleteItem 
            Caption         =   "ลบรายการ"
            Height          =   335
            Left            =   10050
            TabIndex        =   49
            Top             =   3240
            Width           =   1245
         End
         Begin VB.CommandButton cmdEditItem 
            Caption         =   "แก้ไขรายการ"
            Height          =   335
            Left            =   10050
            TabIndex        =   48
            Top             =   2880
            Width           =   1245
         End
         Begin VB.CommandButton cmdAddItem 
            Caption         =   "เพิ่มรายการ"
            Height          =   335
            Left            =   10050
            TabIndex        =   47
            Top             =   2500
            Width           =   1245
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2135
            Left            =   120
            TabIndex        =   34
            Top             =   210
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   3757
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
            Column(1)       =   "frmEMSS474.frx":0005
            Column(2)       =   "frmEMSS474.frx":00CD
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS474.frx":0171
            FormatStyle(2)  =   "frmEMSS474.frx":0251
            FormatStyle(3)  =   "frmEMSS474.frx":03AD
            FormatStyle(4)  =   "frmEMSS474.frx":045D
            FormatStyle(5)  =   "frmEMSS474.frx":0511
            FormatStyle(6)  =   "frmEMSS474.frx":05E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS474.frx":06A1
         End
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1350
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   2520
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
            Left            =   1350
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   3240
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
            Left            =   1350
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   3600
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
         Begin EMS.SmartTextBox txtUnitPrice 
            Height          =   315
            Left            =   7700
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   3240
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
         Begin EMS.SmartTextBox txtPartTypeCode 
            Height          =   315
            Left            =   1350
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   2880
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
            Left            =   2600
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   2520
            Width           =   2595
            _ExtentX        =   4577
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
            Left            =   2600
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   3240
            Width           =   2595
            _ExtentX        =   4577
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
         Begin EMS.SmartTextBox txtPartTypeName 
            Height          =   315
            Left            =   2360
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   2880
            Width           =   2830
            _ExtentX        =   5001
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   7700
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   2520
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
         Begin EMS.SmartTextBox txtReturnQuantity 
            Height          =   315
            Left            =   7700
            TabIndex        =   54
            Top             =   2880
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999999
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
         Begin EMS.SmartTextBox txtTotalPrice 
            Height          =   315
            Left            =   7700
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   3600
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
         Begin EMS.SmartTextBox txtFillIn 
            Height          =   315
            Left            =   3500
            TabIndex        =   80
            Top             =   3600
            Width           =   1695
            _ExtentX        =   2990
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
         Begin VB.CommandButton cmdCancelItem 
            Caption         =   "ยกเลิกรายการ"
            Height          =   335
            Left            =   10050
            TabIndex        =   82
            Top             =   2880
            Width           =   1245
         End
         Begin VB.CommandButton cmdSaveItem 
            Caption         =   "บันทึกรายการ"
            Height          =   335
            Left            =   10050
            TabIndex        =   83
            Top             =   2500
            Width           =   1245
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   9480
            TabIndex        =   90
            Top             =   3660
            Width           =   285
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   9480
            TabIndex        =   89
            Top             =   3300
            Width           =   285
         End
         Begin VB.Label lblFillIn 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บรรจุใน"
            Height          =   195
            Left            =   2840
            TabIndex        =   81
            Top             =   3660
            Width           =   585
         End
         Begin VB.Label lblTotalPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคารวม"
            Height          =   195
            Left            =   6970
            TabIndex        =   58
            Top             =   3660
            Width           =   630
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนคงเหลือที่สามารถคืนได้"
            Height          =   195
            Left            =   5500
            TabIndex        =   56
            Top             =   2580
            Width           =   2100
         End
         Begin VB.Label lblReturnQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่คืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6775
            TabIndex        =   55
            Top             =   2940
            Width           =   825
         End
         Begin VB.Label lblPartType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            Height          =   195
            Left            =   120
            TabIndex        =   39
            Top             =   2940
            Width           =   1155
         End
         Begin VB.Label lblUnitPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อหน่วย"
            Height          =   195
            Left            =   6640
            TabIndex        =   38
            Top             =   3300
            Width           =   960
         End
         Begin VB.Label lblUnit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   195
            Left            =   630
            TabIndex        =   37
            Top             =   3660
            Width           =   645
         End
         Begin VB.Label lblPart 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            Height          =   195
            Left            =   315
            TabIndex        =   36
            Top             =   3300
            Width           =   960
         End
         Begin VB.Label lblMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            Height          =   195
            Left            =   690
            TabIndex        =   35
            Top             =   2580
            Width           =   585
         End
      End
      Begin VB.Frame fra2 
         BackColor       =   &H00E8EFE0&
         Height          =   4050
         Left            =   90
         TabIndex        =   61
         Top             =   1950
         Width           =   11445
         Begin VB.Frame fraReceive 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้รับ"
            Height          =   1455
            Left            =   5760
            TabIndex        =   69
            Top             =   1500
            Width           =   5600
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   4
               Left            =   5025
               Style           =   1  'Graphical
               TabIndex        =   70
               TabStop         =   0   'False
               Top             =   330
               Width           =   365
            End
            Begin EMS.SmartTextBox txtReceivePosition 
               Height          =   315
               Left            =   885
               TabIndex        =   71
               Top             =   780
               Width           =   3100
               _ExtentX        =   5477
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
               Height          =   315
               Index           =   4
               Left            =   3930
               TabIndex        =   72
               Top             =   330
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReceiveName 
               Height          =   315
               Left            =   190
               TabIndex        =   85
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
               Left            =   3345
               TabIndex        =   74
               Top             =   390
               Width           =   480
            End
            Begin VB.Label lblReceivePosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   210
               TabIndex        =   73
               Top             =   840
               Width           =   600
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   8730
            Style           =   1  'Graphical
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   600
            Width           =   365
         End
         Begin VB.Frame fraSend 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้จัดส่ง"
            ForeColor       =   &H00FF0000&
            Height          =   1455
            Left            =   100
            TabIndex        =   62
            Top             =   1500
            Width           =   5600
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   3
               Left            =   5055
               Style           =   1  'Graphical
               TabIndex        =   63
               TabStop         =   0   'False
               Top             =   330
               Width           =   365
            End
            Begin EMS.SmartTextBox txtSendPosition 
               Height          =   315
               Left            =   870
               TabIndex        =   64
               Top             =   780
               Width           =   3100
               _ExtentX        =   5477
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
               Height          =   315
               Index           =   3
               Left            =   3960
               TabIndex        =   65
               Top             =   330
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboSendName 
               Height          =   315
               Left            =   175
               TabIndex        =   84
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
               Left            =   210
               TabIndex        =   67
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
               Left            =   3405
               TabIndex        =   66
               Top             =   390
               Width           =   480
            End
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   7620
            TabIndex        =   75
            Top             =   600
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSendBy 
            Height          =   315
            Left            =   1200
            TabIndex        =   76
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
         Begin VB.Label lblSendBy 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ส่งไปโดย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   78
            Top             =   660
            Width           =   645
         End
         Begin VB.Label lblSendDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7240
            TabIndex        =   77
            Top             =   660
            Width           =   315
         End
      End
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   1570
         Width           =   5835
         _ExtentX        =   10292
         _ExtentY        =   661
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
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
         Left            =   9835
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1700
         _ExtentX        =   2990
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
         Left            =   6690
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1695
         _ExtentX        =   2990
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
         Left            =   3690
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1695
         _ExtentX        =   2990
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
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1700
         _ExtentX        =   2990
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
         Height          =   1300
         Left            =   120
         TabIndex        =   8
         Top             =   200
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9210
            Style           =   1  'Graphical
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   160
            Width           =   365
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   6335
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   160
            Width           =   365
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   315
            Left            =   3525
            Style           =   1  'Graphical
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   160
            Width           =   365
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1200
            TabIndex        =   25
            Top             =   160
            Width           =   2295
            _ExtentX        =   4048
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
         Begin EMS.SmartTextBox txtFromSection 
            Height          =   315
            Left            =   1200
            TabIndex        =   26
            Top             =   520
            Width           =   2295
            _ExtentX        =   4048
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
            Left            =   1200
            TabIndex        =   27
            Top             =   885
            Width           =   9640
            _ExtentX        =   17013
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
            Left            =   5160
            TabIndex        =   30
            Top             =   160
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   8040
            TabIndex        =   32
            Top             =   160
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtToSection 
            Height          =   315
            Left            =   4405
            TabIndex        =   33
            Top             =   520
            Width           =   2295
            _ExtentX        =   4048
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
         Begin EMS.SmartTextBox txtF104No 
            Height          =   315
            Left            =   8040
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   525
            Width           =   2800
            _ExtentX        =   4948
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
         Begin VB.Label lblF104No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "พ.1-04 เลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7065
            TabIndex        =   52
            Top             =   580
            Width           =   870
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H80000008&
            Height          =   195
            Left            =   430
            TabIndex        =   24
            Top             =   940
            Width           =   675
         End
         Begin VB.Label lblToSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4110
            TabIndex        =   23
            Top             =   580
            Width           =   180
         End
         Begin VB.Label lblFromSection 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            Height          =   195
            Left            =   835
            TabIndex        =   22
            Top             =   580
            Width           =   270
         End
         Begin VB.Label lblReturnDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับคืน"
            Height          =   195
            Left            =   7200
            TabIndex        =   21
            Top             =   220
            Width           =   735
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4220
            TabIndex        =   20
            Top             =   220
            Width           =   840
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   220
            TabIndex        =   19
            Top             =   220
            Width           =   885
         End
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8070
         TabIndex        =   86
         Top             =   1670
         Width           =   555
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5940
         TabIndex        =   18
         Top             =   6120
         Width           =   675
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8860
         TabIndex        =   17
         Top             =   6120
         Width           =   885
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   0
         Left            =   2920
         TabIndex        =   16
         Top             =   6120
         Width           =   645
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   180
         TabIndex        =   15
         Top             =   6120
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   335
      Left            =   1260
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   335
      Left            =   2400
      TabIndex        =   2
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   335
      Left            =   3540
      TabIndex        =   3
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   335
      Left            =   4680
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   335
      Left            =   120
      TabIndex        =   0
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   335
      Left            =   9420
      TabIndex        =   5
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   335
      Left            =   10560
      TabIndex        =   6
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   335
      Left            =   10560
      TabIndex        =   60
      Top             =   6600
      Visible         =   0   'False
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS474"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS474"
Private Const FORM_TITLE = "การคืนอะไหล่"
Private Const SCREEN_ID = "EMSS474"

Private Const CONST_PART_REQ_ID = 0
Private Const CONST_F104_NO = 1
Private Const CONST_F104_DATE = 2

Private Const CONST_STATUS_O = "O"          'จัดทำเอกสาร
Private Const CONST_STATUS_S = "S"           'ส่งคลังพัสดุ
Private Const CONST_STATUS_C = "C"           'รับแล้ว

Private Const CONST_SERVICE_OPTION_E = "E"        'แก้ไข
Private Const CONST_SERVICE_OPTION_S = "S"        'ส่งคลังพัสดุ
Private Const CONST_SERVICE_OPTION_C = "C"        'ยกเลิกส่งคลังพัสดุ

Private Const CONST_F104_STATUS_CLOSE = "C"

Private mCArray As CgrdArray
Private mCArrayP As CgrdArray
Private mCArrayTmp As CgrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mPartReturnId As String
Private mPartReqID As String
Private mServiceOption As String
Private mDocSTATUS As String
Private mFlagProcessByUser As Boolean
Private mFillin As String
Private mFlagDocNoOK As Boolean
Private mTmpDocNo As String

Private Enum COL
    C_SEQUENCE = 0
    C_PART_ID
    C_PART_CODE
    C_PART_NAME
    C_QUANTITY
    C_REMAIN_QTY
    C_UNIT_SHORT_NAME
    C_MAKE_CODE
    C_MAKE_NAME
    C_PART_TYPE_CODE
    C_PART_TYPE_NAME
    C_UNIT_PRICE
    C_RETURN_QUANTITY
    C_FILL_IN
    C_PART_PAY_ID
    C_COUNT
End Enum

Private Enum PCOL
    C_P_CHECKBOX = 0
    C_P_PART_TYPE_CODE
    C_P_MAKE_CODE
    C_P_PART_CODE
    C_P_PART_NAME
    C_P_UNIT_SHORT_NAME
    C_P_QUANTITY
    C_P_REMAIN_QTY
    C_P_UNIT_PRICE
    C_P_RETURN_QUANTITY
    C_P_PART_ID
    C_P_MAKE_NAME
    C_P_PART_TYPE_NAME
    C_P_PART_PAY_ID
    C_P_COUNT
End Enum

'###############################################
'##                                              Property                                                   ##
'###############################################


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
    Call mLock.init(Me)
    
    Me.tag = SCREEN_ID & "-" & gCurrBudgetType
    cmdAdd.tag = "ADD"
    cmdEdit.tag = "EDIT"
    cmdDelete.tag = "DELETE"
    cmdSearch.tag = "SEARCH"
    cmdDocNo.tag = "SEARCH"
    cmdPrint.tag = "PRINT"
    cmdApprove.tag = "APPROVE"
    cmdCancelApprove.tag = "CANCEL_APPROVE"
    Call InitForm_Style(Me)

   Call InitData
   Call InitGrid
   Call SetTabIndex
   Call SetInitControlProperty
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set frmEMSS474 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearMainData
   mPartReturnId = ""
   
   If Not GetLastReturnSign Then
      GoTo BEFORE_EXIT
   End If
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mServiceOption = CONST_SERVICE_OPTION_E
   
   mMainMode = Edit
   If mDocSTATUS = CONST_STATUS_O Then
      mSubMode = Ready
   Else
      mSubMode = Initial
   End If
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " เอกสารคืนอะไหล่ "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteReturn Then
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim Errcode As Long
   Dim clsReport As clsReport
   
   Set clsReport = New clsRptEMSF308
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mPartReturnId, "PART_RETURN_ID")
   
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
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

Private Sub cmdUpdateDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Select Case mDocSTATUS
      Case CONST_STATUS_O
         If MsgBox(GetMsg(Confirmation, "ส่งคลังพัสดุ "), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         mServiceOption = CONST_SERVICE_OPTION_S
         
      Case CONST_STATUS_S
         If MsgBox(GetMsg(Confirmation, "ยกเลิกส่งคลัง "), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         mServiceOption = CONST_SERVICE_OPTION_C
         
      Case Else
         GoTo BEFORE_EXIT
   End Select
   
   If Not UpdateReturn Then
      GoTo BEFORE_EXIT
   End If

   Call SetLocalMode
   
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

Private Sub cmdF104_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS333s
   
   Set frm = New frmEMSS333s
   gFlagForJob = "A"
   frm.SetDocStatus = CONST_F104_STATUS_CLOSE
   frm.show vbModal
   
   If frm.gConfirm Then
      Call ClearSubData
      mPartReqID = frm.PartReqID
      txtF104No.Text = frm.DOC_NO
   End If
   
   Unload frm

BEFORE_EXIT:
   gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF104_Click")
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
   
   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode = Add Then
      If Not InsertReturn Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mMainMode = Edit Then
      mServiceOption = CONST_SERVICE_OPTION_E
      If Not UpdateReturn Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetReturn Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mMainMode = Add Then
      Call ClearMainData
      mMainMode = Initial
      mSubMode = Initial
      
   ElseIf mMainMode = Edit Then
      Call ClearMainData
      If Not GetReturn Then
         GoTo BEFORE_EXIT
      End If
      mMainMode = Ready
      mSubMode = Initial
   End If
   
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

Private Sub cmdAddItem_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   Dim pData(COL.C_COUNT) As String
   Dim frm As frmEMSS474p
   
   Set frm = New frmEMSS474p
   
   If Len(Trim$(mPartReqID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "พ.1-04 เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cmdF104.Enabled Then
         cmdF104.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   frm.SetPartReqID = mPartReqID
   frm.SetPartReturnId = mPartReturnId
   frm.SetFill_In = mFillin
   Set frm.SetCArray = mCArray
   frm.show vbModal
   
   If Not frm.GetConfirm Then
      GoTo BEFORE_EXIT
   End If
   
   Set mCArrayP = frm.GetCArray
   mFillin = frm.GetFill_In
   mCArray.Clear
   
   For i = 1 To mCArrayP.ItemCount
      pData(COL.C_SEQUENCE) = str(i)
      pData(COL.C_PART_ID) = mCArrayP.data(i, PCOL.C_P_PART_ID)
      pData(COL.C_PART_CODE) = mCArrayP.data(i, PCOL.C_P_PART_CODE)
      pData(COL.C_PART_NAME) = mCArrayP.data(i, PCOL.C_P_PART_NAME)
      pData(COL.C_QUANTITY) = mCArrayP.data(i, PCOL.C_P_QUANTITY)
      pData(COL.C_REMAIN_QTY) = mCArrayP.data(i, PCOL.C_P_REMAIN_QTY)
      pData(COL.C_UNIT_SHORT_NAME) = mCArrayP.data(i, PCOL.C_P_UNIT_SHORT_NAME)
      pData(COL.C_MAKE_CODE) = mCArrayP.data(i, PCOL.C_P_MAKE_CODE)
      pData(COL.C_MAKE_NAME) = mCArrayP.data(i, PCOL.C_P_MAKE_NAME)
      pData(COL.C_PART_TYPE_CODE) = mCArrayP.data(i, PCOL.C_P_PART_TYPE_CODE)
      pData(COL.C_PART_TYPE_NAME) = mCArrayP.data(i, PCOL.C_P_PART_TYPE_NAME)
      pData(COL.C_UNIT_PRICE) = mCArrayP.data(i, PCOL.C_P_UNIT_PRICE)
      pData(COL.C_RETURN_QUANTITY) = Format_Number(mCArrayP.data(i, PCOL.C_P_RETURN_QUANTITY), 0, True)
      pData(COL.C_FILL_IN) = mFillin
      pData(COL.C_PART_PAY_ID) = mCArrayP.data(i, PCOL.C_P_PART_PAY_ID)
      
      mCArray.Add (pData)
   Next i
   
   mCGridEx.Rebind
   Set frm = Nothing
   
   Call SetLocalMode
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   i = grdData.row
   mCArray.data(i, COL.C_FILL_IN) = Trim$(txtFillIn.Text)
   mCArray.data(i, COL.C_RETURN_QUANTITY) = txtReturnQuantity.Text
   
   mCGridEx.RefreshRowIndex (i)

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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการอะไหล่ "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.data(i, COL.C_SEQUENCE) = i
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveItem_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   Dim pData(COL.C_COUNT) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   If mSubMode = Edit Then
      i = grdData.row
      mCArray.data(i, COL.C_FILL_IN) = Trim$(txtFillIn.Text)
      mCArray.data(i, COL.C_RETURN_QUANTITY) = txtReturnQuantity.Text
      
      mCGridEx.Rebind
      grdData.row = i
   End If
   
   mSubMode = Ready
   Call SetLocalMode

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
   If Not mLock.lockUI Then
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelItem_Click")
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
   Me.Enabled = True
   If mskDate(index).Enabled Then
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
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   err.Raise gErrhandler.LastErrNo, "SmartTab1_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Ready And mMainMode <> Initial Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData(txtDocNo.name)
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or (mMainMode <> Ready And mMainMode <> Initial) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เอกสารเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mPartReturnId = ""
   If Not GetReturn Then
      Me.Enabled = True
      If txtDocNo.Enabled Then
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
   
   txtMakeCode.Text = mCArray.data(grdData.row, COL.C_MAKE_CODE)
   txtMakeName.Text = mCArray.data(grdData.row, COL.C_MAKE_NAME)
   txtPartTypeCode.Text = mCArray.data(grdData.row, COL.C_PART_TYPE_CODE)
   txtPartTypeName.Text = mCArray.data(grdData.row, COL.C_PART_TYPE_NAME)
   txtPartCode.Text = mCArray.data(grdData.row, COL.C_PART_CODE)
   txtPartName.Text = mCArray.data(grdData.row, COL.C_PART_NAME)
   txtUnit.Text = mCArray.data(grdData.row, COL.C_UNIT_SHORT_NAME)
   txtUnitPrice.Text = mCArray.data(grdData.row, COL.C_UNIT_PRICE)
   txtFillIn.Text = mCArray.data(grdData.row, COL.C_FILL_IN)
   txtQuantity.Text = mCArray.data(grdData.row, COL.C_REMAIN_QTY)
   txtReturnQuantity.Text = mCArray.data(grdData.row, COL.C_RETURN_QUANTITY)
   txtTotalPrice.Text = Format_Number(str(CDbl(txtReturnQuantity.Text) * CDbl(txtUnitPrice.Text)), 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReturnQuantity_Change()
On Error GoTo ErrHandle

   If GetLenght(txtReturnQuantity.Text) = 0 Or GetLenght(txtUnitPrice.Text) = 0 Then
      txtTotalPrice.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtTotalPrice.Text = Format_Number(str(CDbl(txtReturnQuantity.Text) * CDbl(txtUnitPrice.Text)), 2, True)
   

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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTab Then
         obj.TabStop = False
      ElseIf Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
         obj.TabStop = True
      End If
   Next
   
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
   txtQuantity.TabIndex = index
   index = index + 1
   txtReturnQuantity.TabIndex = index
   index = index + 1
   cmdAddItem.TabIndex = index
   index = index + 1
   cmdEditItem.TabIndex = index
   index = index + 1
   cmdDeleteItem.TabIndex = index
   index = index + 1
   cmdSaveItem.TabIndex = index
   index = index + 1
   cmdCancelItem.TabIndex = index
   index = index + 1
   txtSendBy.TabIndex = index
   index = index + 1
   mskDate(2).TabIndex = index
   index = index + 1
   cmdDate(2).TabIndex = index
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
   cmdAdd.TabIndex = index
   index = index + 1
   cmdEdit.TabIndex = index
   index = index + 1
   cmdDelete.TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdPrint.TabIndex = index
   index = index + 1
   cmdUpdateDoc.TabIndex = index
   index = index + 1
   cmdF104.TabIndex = index
   index = index + 1
   cmdSave.TabIndex = index
   index = index + 1
   cmdCancel.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDocNo.maxLength = 20
   txtFromSection.maxLength = 100
   txtToSection.maxLength = 100
   txtRemark.maxLength = 250
   
   txtFillIn.maxLength = 50
   txtReturnQuantity.alignment = vbRightJustify
   txtReturnQuantity.InputStyle = eNumberHasComma
   txtReturnQuantity.MaxValue = 999999
   txtTotalPrice.MaxValue = 100000000000000#
   txtTotalPrice.InputStyle = eCurrency
   
   txtSendBy.maxLength = 100
   txtSendPosition.maxLength = 100
   txtReceivePosition.maxLength = 100

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub MySeachClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS475
   
   Set frm = New frmEMSS475
   frm.show vbModal, Me
   
   If Not frm.GetConfirm Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   mPartReturnId = frm.GetPartReturnID
   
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
   err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, False, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่จ่าย", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนคงเหลือที่สามารถคืนได้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่คืน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บรรจุใน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_PAY_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 23

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   'MainMode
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
         
         txtDocNo.Enabled = True
         cmdUpdateDoc.Visible = False
         cmdF104.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
      
         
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
         
         txtDocNo.Enabled = True
         cmdF104.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         
         Select Case mDocSTATUS
            Case CONST_STATUS_O
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            
               cmdUpdateDoc.Caption = "ส่งคลังพัสดุ"
               cmdUpdateDoc.Visible = True
               cmdUpdateDoc.Enabled = cBoolTag(cmdApprove.tag)
               
            Case CONST_STATUS_S
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = False
               
               cmdUpdateDoc.Caption = "ยกเลิกส่งคลัง"
               cmdUpdateDoc.Visible = True
               cmdUpdateDoc.Enabled = cBoolTag(cmdCancelApprove.tag)
               
            Case Else
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
               cmdUpdateDoc.Caption = "ยกเลิกส่งคลัง"
               cmdUpdateDoc.Visible = True
               cmdUpdateDoc.Enabled = False
               
         End Select
         
         
      Case Add
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         txtFromSection.Enabled = True
         txtToSection.Enabled = True
         txtRemark.Enabled = True
         
         txtSendBy.Enabled = True
         mskDate(2).Enabled = True
         cmdDate(2).Enabled = True
         cboSendName.Enabled = True
         txtSendPosition.Enabled = True
         mskDate(3).Enabled = True
         cmdDate(3).Enabled = True
         cboReceiveName.Enabled = True
         txtReceivePosition.Enabled = True
         mskDate(4).Enabled = True
         cmdDate(4).Enabled = True
         
         cmdUpdateDoc.Visible = False
         cmdUpdateDoc.Enabled = False
         cmdF104.Visible = True
         cmdF104.Enabled = True
         
      Case Edit
         If mDocSTATUS = CONST_STATUS_O Then
            txtDocNo.Enabled = True
            cmdDocNo.Enabled = False
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            txtFromSection.Enabled = True
            txtToSection.Enabled = True
            txtRemark.Enabled = True
            cmdF104.Visible = True
            cmdF104.Enabled = True
         Else
            txtDocNo.Enabled = False
            cmdDocNo.Enabled = False
            mskDate(0).Enabled = False
            cmdDate(0).Enabled = False
            txtFromSection.Enabled = False
            txtToSection.Enabled = False
            txtRemark.Enabled = False
            cmdF104.Visible = True
            cmdF104.Enabled = False
         End If
         
         txtSendBy.Enabled = True
         mskDate(2).Enabled = True
         cmdDate(2).Enabled = True
         cboSendName.Enabled = True
         txtSendPosition.Enabled = True
         mskDate(3).Enabled = True
         cmdDate(3).Enabled = True
         cboReceiveName.Enabled = True
         txtReceivePosition.Enabled = True
         mskDate(4).Enabled = True
         cmdDate(4).Enabled = True
         
         cmdUpdateDoc.Visible = False
         cmdUpdateDoc.Enabled = False
         
         
   End Select
   
   'SubMode
   Select Case mSubMode
      Case Initial
         grdData.Enabled = True
         
         lblReturnQuantity.ForeColor = CONST_TEXT_BLACK
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         txtReturnQuantity.Enabled = False
         txtFillIn.Enabled = False
         
      Case Ready
         grdData.Enabled = True
         
         lblReturnQuantity.ForeColor = CONST_TEXT_BLUE
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = True
         cmdDeleteItem.Visible = True
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False

         If mCArray.ItemCount > 0 Then
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = True
            cmdDeleteItem.Enabled = True
            
            txtReturnQuantity.Enabled = True
            txtFillIn.Enabled = True
         Else
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Enabled = False
            
            txtReturnQuantity.Enabled = False
            txtFillIn.Enabled = False
         End If
         
      Case Add
         grdData.Enabled = True
         
         lblReturnQuantity.ForeColor = CONST_TEXT_BLUE
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = True
         cmdSaveItem.Enabled = True
         cmdCancelItem.Visible = True
         cmdCancelItem.Enabled = True
         
         txtFillIn.Enabled = False
         txtReturnQuantity.Enabled = False
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim clsValidateOfficer As clsValidateCboOfficer
   Set clsValidateOfficer = New clsValidateCboOfficer
   
   ValidateMainData = False
   
  If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เอกสารเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่เอกสาร") Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Missing_Data, "รายการอะไหล่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      If grdData.Enabled Then
         grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtSendBy.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ส่งไปโดย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If txtSendBy.Enabled Then
         txtSendBy.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่ส่ง", True, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskDate(0).Text, mskDate(2).Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, "วันที่ส่ง", " วันที่ส่งต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskDate(2).Enabled Then
         mskDate(2).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboSendName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อผู้จัดส่ง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If cboSendName.Enabled Then
         cboSendName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtSendPosition.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้จัดส่ง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If txtSendPosition.Enabled Then
         txtSendPosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(3), "วันที่ลงนามผู้จัดส่ง", True, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskDate(0).Text, mskDate(3).Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, "วันที่ลงนามผู้จัดส่ง", " วันที่ลงนามผู้จัดส่งต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskDate(3).Enabled Then
         mskDate(3).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboReceiveName.Text)) <> 0 Or Len(Trim$(txtReceivePosition.Text)) <> 0 Then
      If Len(Trim$(cboReceiveName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If cboReceiveName.Enabled Then
            cboReceiveName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtReceivePosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If txtReceivePosition.Enabled Then
            txtReceivePosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(4), "วันที่ลงนามผู้รับ", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(4).Text <> gConstMskDate Then
      If DateCompare(mskDate(0).Text, mskDate(4).Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ลงนามผู้รับ", " วันที่ลงนามผู้รับต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskDate(4).Enabled Then
            mskDate(4).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'Validate Combo Officer
   Call clsValidateOfficer.AddCombo(cboSendName)
   Call clsValidateOfficer.AddCombo(cboReceiveName)
   If Not clsValidateOfficer.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData() As Boolean
On Error GoTo ErrHandle

   ValidateSubData = False
   
   If Len(Trim$(txtReturnQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนที่คืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf val(Trim$(txtReturnQuantity.Text)) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน", " (จำนวนที่คืนต้องมากกว่า 0)"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Trim$(txtReturnQuantity.Text)) > CDbl(Trim$(txtQuantity.Text)) Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน", " (จำนวนที่คืนต้องไม่มากกว่าจำนวนคงเหลือที่สามารถคืนได้)"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         SmartTab1.Selected(0) = True
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateSubData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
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
   
   mPartReqID = ""
   mFillin = ""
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
   err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle
   
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtPartTypeCode.Text = ""
   txtPartTypeName.Text = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtUnit.Text = ""
   txtUnitPrice.Text = ""
   txtFillIn.Text = ""
   txtQuantity.Text = ""
   txtReturnQuantity.Text = ""
   txtTotalPrice.Text = ""
   
   mFillin = ""
   mCArray.Clear
   mCGridEx.Rebind
   
   mSubMode = Ready
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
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

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_P) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   If lngRetCode <> RET_OK Then GoTo BEFORE_EXIT
   
   mPartReturnId = SASDGetValue(gSASc, lngSout, "PART_RET_ID")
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
   ReDim pData(COL.C_COUNT - 1) As String
   ReDim aStart(COL.C_COUNT - 1) As Long
   ReDim aString(COL.C_COUNT - 1) As String
   ReDim aEof(COL.C_COUNT - 1) As Boolean

   For i = 0 To COL.C_COUNT - 1
      aStart(i) = 1
   Next i

   aString(COL.C_SEQUENCE) = ""
   aString(COL.C_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(COL.C_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(COL.C_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(COL.C_QUANTITY) = SASDGetValue(gSASc, lngSout, "PAY_QTY")
   aString(COL.C_REMAIN_QTY) = SASDGetValue(gSASc, lngSout, "REMAIN_QTY")
   aString(COL.C_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(COL.C_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(COL.C_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(COL.C_PART_TYPE_CODE) = SASDGetValue(gSASc, lngSout, "PART_TYPE_CODE")
   aString(COL.C_PART_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "PART_TYPE_NAME")
   aString(COL.C_UNIT_PRICE) = SASDGetValue(gSASc, lngSout, "PRICE")
   aString(COL.C_RETURN_QUANTITY) = SASDGetValue(gSASc, lngSout, "QUANTITY")
   aString(COL.C_FILL_IN) = SASDGetValue(gSASc, lngSout, "FILL_IN")
   aString(COL.C_PART_PAY_ID) = SASDGetValue(gSASc, lngSout, "PART_PAY_ID")

   mCArray.Clear

   For i = 0 To lngRowCount - 1

      pData(COL.C_SEQUENCE) = str(i + 1)
      pData(COL.C_PART_ID) = GetParam(aString(COL.C_PART_ID), aStart(COL.C_PART_ID), aEof(COL.C_PART_ID))
      pData(COL.C_PART_CODE) = GetParam(aString(COL.C_PART_CODE), aStart(COL.C_PART_CODE), aEof(COL.C_PART_CODE))
      pData(COL.C_PART_NAME) = GetParam(aString(COL.C_PART_NAME), aStart(COL.C_PART_NAME), aEof(COL.C_PART_NAME))
      pData(COL.C_QUANTITY) = Format_Number(GetParam(aString(COL.C_QUANTITY), aStart(COL.C_QUANTITY), aEof(COL.C_QUANTITY)), 0)
      pData(COL.C_REMAIN_QTY) = Format_Number(GetParam(aString(COL.C_REMAIN_QTY), aStart(COL.C_REMAIN_QTY), aEof(COL.C_REMAIN_QTY)), 0)
      pData(COL.C_UNIT_SHORT_NAME) = GetParam(aString(COL.C_UNIT_SHORT_NAME), aStart(COL.C_UNIT_SHORT_NAME), aEof(COL.C_UNIT_SHORT_NAME))
      pData(COL.C_MAKE_CODE) = GetParam(aString(COL.C_MAKE_CODE), aStart(COL.C_MAKE_CODE), aEof(COL.C_MAKE_CODE))
      pData(COL.C_MAKE_NAME) = GetParam(aString(COL.C_MAKE_NAME), aStart(COL.C_MAKE_NAME), aEof(COL.C_MAKE_NAME))
      pData(COL.C_PART_TYPE_CODE) = GetParam(aString(COL.C_PART_TYPE_CODE), aStart(COL.C_PART_TYPE_CODE), aEof(COL.C_PART_TYPE_CODE))
      pData(COL.C_PART_TYPE_NAME) = GetParam(aString(COL.C_PART_TYPE_NAME), aStart(COL.C_PART_TYPE_NAME), aEof(COL.C_PART_TYPE_NAME))
      pData(COL.C_UNIT_PRICE) = Format_Number(GetParam(aString(COL.C_UNIT_PRICE), aStart(COL.C_UNIT_PRICE), aEof(COL.C_UNIT_PRICE)))
      pData(COL.C_RETURN_QUANTITY) = Format_Number(GetParam(aString(COL.C_RETURN_QUANTITY), aStart(COL.C_RETURN_QUANTITY), aEof(COL.C_RETURN_QUANTITY)), 0)
      pData(COL.C_FILL_IN) = GetParam(aString(COL.C_FILL_IN), aStart(COL.C_FILL_IN), aEof(COL.C_FILL_IN))
      pData(COL.C_PART_PAY_ID) = GetParam(aString(COL.C_PART_PAY_ID), aStart(COL.C_PART_PAY_ID), aEof(COL.C_PART_PAY_ID))

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx.Rebind
   
   'Relate Detail [E7_PART_RETURN_REQ]
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT_1"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT_1"))
   
   If lngRowCount > 0 Then
      ReDim aStart(lngRowCount - 1) As Long
      ReDim aEof(lngRowCount - 1) As Boolean
      
      For i = 0 To lngRowCount - 1
         aStart(i) = 1
      Next i
      
      For i = 0 To lngRowCount - 1
         
         strTmpRecord = SASDGetValue_Array(gSASc, lngSout, "RECORD_1", i)
         
         For j = 0 To lngColCount - 1
         
            Select Case j
               Case CONST_PART_REQ_ID
                  mPartReqID = GetParam(strTmpRecord, aStart(i), aEof(i))
               
               Case CONST_F104_NO
                  txtF104No.Text = GetParam(strTmpRecord, aStart(i), aEof(i))
               
               Case CONST_F104_DATE
'                   = UserDateToThai(GetParam(strTmpRecord, aStart(i), aEof(i)))
               
            End Select
         Next j
      Next i

   End If
   
   mFlagDocNoOK = True
   mTmpDocNo = Trim$(txtDocNo.Text)
   
   GetReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetReturn")
   err.Raise gErrhandler.LastErrNo, "GetReturn", gErrhandler.LastErrMsg
End Function

Private Function GetLastReturnSign() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long

   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   GetLastReturnSign = False
   
   strServiceName = "E7_GetLastReturnSign"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_P) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   cboSendName.TextStamp (SASDGetValue(gSASc, lngSout, "SEND_NAME"))
   txtSendPosition.Text = SASDGetValue(gSASc, lngSout, "SEND_POSITION")
   cboReceiveName.TextStamp (SASDGetValue(gSASc, lngSout, "RECEIVE_NAME"))
   txtReceivePosition.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   
   GetLastReturnSign = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart")
   err.Raise gErrhandler.LastErrNo, "GetPart", gErrhandler.LastErrMsg
End Function

Private Function InsertReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim Rowcount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   InsertReturn = False
   
   strServiceName = "E7_InsReturn"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If

   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_P) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "FROM_SECTION", Trim$(txtFromSection.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "TO_SECTION", Trim$(txtToSection.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "SEND_BY", Trim$(txtSendBy.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "SEND_DATE", DateDMY2YMD(Trim$(mskDate(2).Text))) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "SEND_NAME", Trim$(cboSendName.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "SEND_POSITION", Trim$(txtSendPosition.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "SIGN_SEND_DATE", DateDMY2YMD(Trim$(mskDate(3).Text))) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePosition.Text)) Then GoTo BEFORE_EXIT:

   If mskDate(4).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "SIGN_RECEIVE_DATE", DateDMY2YMD(Trim$(mskDate(4).Text))) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", CONST_STATUS_O) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT:


   Rowcount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray.data(i, COL.C_PART_ID), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray.data(i, COL.C_RETURN_QUANTITY), 0, False), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", Format_Number(mCArray.data(i, COL.C_UNIT_PRICE), , False), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_PAY_ID", mCArray.data(i, COL.C_PART_PAY_ID), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PAY_QTY", Format_Number(mCArray.data(i, COL.C_QUANTITY), 0, False), Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "REC_TYPE", "", Rowcount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "FILL_IN", mCArray.data(i, COL.C_FILL_IN), Rowcount) Then GoTo BEFORE_EXIT
         Rowcount = Rowcount + 1
   Next i

   If Not SASDAddVar(gSASc, lngSin, "PART_ID_CNT", Trim$(str(Rowcount))) Then GoTo BEFORE_EXIT:

   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_CNT", "1") Then     'Fix มี พ.1-04 ใบเดียว
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID[0]", mPartReqID) Then GoTo BEFORE_EXIT:

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then GoTo BEFORE_EXIT

   mPartReturnId = SASDGetValue(gSASc, lngSout, "PART_RETURN_ID")
   
   InsertReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertReturn")
   err.Raise gErrhandler.LastErrNo, "InsertReturn", gErrhandler.LastErrMsg
End Function

Private Function UpdateReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim Rowcount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   UpdateReturn = False
   
   strServiceName = "E7_UpdReturn"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If

   'Add Var
   Select Case mServiceOption
      'แก้ไข
      Case CONST_SERVICE_OPTION_E
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPTION_E) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnId) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
            GoTo BEFORE_EXIT:
         End If
         If mskDate(1).Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then
               GoTo BEFORE_EXIT:
            End If
         End If
         If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_P) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "FROM_SECTION", Trim$(txtFromSection.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "TO_SECTION", Trim$(txtToSection.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "SEND_BY", Trim$(txtSendBy.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "SEND_DATE", DateDMY2YMD(Trim$(mskDate(2).Text))) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "SEND_NAME", Trim$(cboSendName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "SEND_POSITION", Trim$(txtSendPosition.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "SIGN_SEND_DATE", DateDMY2YMD(Trim$(mskDate(3).Text))) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePosition.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If mskDate(4).Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, lngSin, "SIGN_RECEIVE_DATE", DateDMY2YMD(Trim$(mskDate(4).Text))) Then
               GoTo BEFORE_EXIT:
            End If
         End If
         If Not SASDAddVar(gSASc, lngSin, "STATUS", mDocSTATUS) Then
            GoTo BEFORE_EXIT:
         End If

          If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
            GoTo BEFORE_EXIT:
         End If

         Rowcount = 0
         For i = 1 To mCArray.ItemCount
               If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray.data(i, COL.C_PART_ID), Rowcount) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray.data(i, COL.C_RETURN_QUANTITY), 0, False), Rowcount) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", Format_Number(mCArray.data(i, COL.C_UNIT_PRICE), , False), Rowcount) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array(gSASc, lngSin, "PART_PAY_ID", mCArray.data(i, COL.C_PART_PAY_ID), Rowcount) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array(gSASc, lngSin, "PAY_QTY", Format_Number(mCArray.data(i, COL.C_QUANTITY), 0, False), Rowcount) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array(gSASc, lngSin, "REC_TYPE", "", Rowcount) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array(gSASc, lngSin, "FILL_IN", mCArray.data(i, COL.C_FILL_IN), Rowcount) Then GoTo BEFORE_EXIT
               Rowcount = Rowcount + 1
         Next i

         If Not SASDAddVar(gSASc, lngSin, "PART_CNT", Trim$(str(Rowcount))) Then
            GoTo BEFORE_EXIT:
         End If
            If Not SASDAddVar(gSASc, lngSin, "PART_REQ_CNT", "1") Then     'Fix มี พ.1-04 ใบเดียว
               GoTo BEFORE_EXIT:
            End If
            If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID[0]", mPartReqID) Then
               GoTo BEFORE_EXIT:
            End If

      'ส่งคลังพัสดุ
      Case CONST_SERVICE_OPTION_S
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPTION_S) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnId) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "STATUS", mDocSTATUS) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
            GoTo BEFORE_EXIT:
         End If

      'ยกเลิกส่งคลังพัสดุ
      Case CONST_SERVICE_OPTION_C
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPTION_C) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnId) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "STATUS", mDocSTATUS) Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
            GoTo BEFORE_EXIT:
         End If

   End Select


   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   Select Case mServiceOption
      Case CONST_SERVICE_OPTION_S
         mDocSTATUS = CONST_STATUS_S
         lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)

      Case CONST_SERVICE_OPTION_C
         mDocSTATUS = CONST_STATUS_O
         lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)

   End Select
   
   UpdateReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateReturn")
   err.Raise gErrhandler.LastErrNo, "UpdateReturn", gErrhandler.LastErrMsg
End Function

Private Function DeleteReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strServiceName As String
   
   DeleteReturn = False
   
   strServiceName = "E7_DelReturn"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If

   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnId) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If


   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If

   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteReturn")
   err.Raise gErrhandler.LastErrNo, "DeleteReturn", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
