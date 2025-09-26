VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS295_V2 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   " "
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4110
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2750
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำ"
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5490
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   11715
      Begin VB.Frame fraTab 
         BackColor       =   &H00FFFFFF&
         Height          =   1755
         Index           =   0
         Left            =   120
         TabIndex        =   41
         Top             =   4290
         Width           =   11505
         Begin VB.Frame Frame5 
            BackColor       =   &H00E8EFE0&
            Height          =   1095
            Left            =   60
            TabIndex        =   51
            Top             =   600
            Width           =   11355
            Begin VB.CommandButton cmdDetailEdit 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Left            =   9840
               TabIndex        =   16
               Top             =   630
               Width           =   1335
            End
            Begin EMS.SmartTextBox txtRentMonth 
               Height          =   315
               Left            =   1410
               TabIndex        =   11
               Top             =   240
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Left            =   2640
               TabIndex        =   12
               Top             =   240
               Width           =   480
               _ExtentX        =   847
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtRentDay 
               Height          =   315
               Left            =   4050
               TabIndex        =   13
               Top             =   240
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtRentHour 
               Height          =   315
               Left            =   5220
               TabIndex        =   14
               Top             =   240
               Width           =   570
               _ExtentX        =   1005
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   4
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
            Begin EMS.SmartTextBox txtEstRentAmt 
               Height          =   315
               Left            =   1410
               TabIndex        =   53
               TabStop         =   0   'False
               Top             =   630
               Width           =   2205
               _ExtentX        =   3889
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   64
               Enabled         =   0   'False
               InputStyle      =   2
               MaxValue        =   99999999999
               MaxLength       =   17
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtEstUtilization 
               Height          =   315
               Left            =   5220
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   630
               Width           =   870
               _ExtentX        =   1535
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   64
               Enabled         =   0   'False
               MaxValue        =   99999999999
               MaxLength       =   17
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtRemark 
               Height          =   315
               Left            =   7170
               TabIndex        =   15
               Top             =   240
               Width           =   3990
               _ExtentX        =   7038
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
            Begin EMS.SmartTextBox txtStdTime 
               Height          =   315
               Left            =   8040
               TabIndex        =   65
               TabStop         =   0   'False
               Top             =   630
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   64
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   99999999999
               MaxLength       =   17
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ต่อปี"
               Height          =   195
               Index           =   15
               Left            =   8910
               TabIndex        =   66
               Top             =   690
               Width           =   300
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เทียบจากชั่วโมงมาตรฐาน"
               Height          =   195
               Index           =   14
               Left            =   6240
               TabIndex        =   64
               Top             =   690
               Width           =   1770
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   6
               Left            =   495
               TabIndex        =   62
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               Height          =   195
               Index           =   13
               Left            =   6435
               TabIndex        =   61
               Top             =   330
               Width           =   675
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   12
               Left            =   4590
               TabIndex        =   60
               Top             =   330
               Width           =   210
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ชั่วโมง"
               Height          =   195
               Index           =   11
               Left            =   5850
               TabIndex        =   59
               Top             =   330
               Width           =   450
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "สัปดาห์"
               Height          =   195
               Index           =   10
               Left            =   3180
               TabIndex        =   58
               Top             =   300
               Width           =   480
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               Height          =   195
               Index           =   9
               Left            =   1920
               TabIndex        =   57
               Top             =   300
               Width           =   390
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   8
               Left            =   3660
               TabIndex        =   56
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ร้อยละ"
               Height          =   195
               Index           =   7
               Left            =   4035
               TabIndex        =   54
               Top             =   690
               Width           =   1170
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   5
               Left            =   60
               TabIndex        =   52
               Top             =   690
               Width           =   1290
            End
         End
         Begin EMS.SmartTextBox txtStepNo 
            Height          =   315
            Left            =   9330
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   210
            Width           =   465
            _ExtentX        =   820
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
         Begin EMS.SmartTextBox txtRateBookType 
            Height          =   315
            Left            =   5460
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   210
            Width           =   885
            _ExtentX        =   1561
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
         Begin EMS.SmartTextBox txtRateDocNo 
            Height          =   315
            Left            =   1500
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   210
            Width           =   2745
            _ExtentX        =   4842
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
         Begin EMS.SmartTextBox txtMonthRateStep 
            Height          =   315
            Left            =   7860
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   210
            Width           =   495
            _ExtentX        =   873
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทค่าเช่า"
            Height          =   195
            Index           =   4
            Left            =   4440
            TabIndex        =   46
            Top             =   270
            Width           =   990
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ช่วงขั้นอัตราค่าเช่า"
            Height          =   195
            Index           =   3
            Left            =   6570
            TabIndex        =   45
            Top             =   270
            Width           =   1275
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นที่"
            Height          =   195
            Index           =   2
            Left            =   8940
            TabIndex        =   44
            Top             =   270
            Width           =   315
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            Height          =   195
            Index           =   1
            Left            =   8400
            TabIndex        =   43
            Top             =   270
            Width           =   390
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบัญชีอัตราค่าเช่า"
            Height          =   195
            Index           =   0
            Left            =   135
            TabIndex        =   42
            Top             =   270
            Width           =   1335
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00C0E0FF&
         Height          =   1755
         Index           =   1
         Left            =   7500
         TabIndex        =   35
         Top             =   4260
         Width           =   3705
         Begin EMS.ComboSelect cboReportName 
            Height          =   315
            Left            =   840
            TabIndex        =   19
            Top             =   270
            Width           =   2685
            _ExtentX        =   4736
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
         Begin VB.CommandButton cmdDate 
            Height          =   270
            Left            =   1965
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   990
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   840
            TabIndex        =   21
            Top             =   990
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReporterPos 
            Height          =   315
            Left            =   840
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   630
            Width           =   2685
            _ExtentX        =   4736
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้รายงาน"
            ForeColor       =   &H00FF0000&
            Height          =   225
            Index           =   8
            Left            =   90
            TabIndex        =   38
            Top             =   270
            Width           =   855
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   165
            Index           =   6
            Left            =   150
            TabIndex        =   37
            Top             =   630
            Width           =   600
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   435
            TabIndex        =   36
            Top             =   990
            Width           =   315
         End
      End
      Begin GridEX20.GridEX GridData 
         Height          =   3255
         Left            =   120
         TabIndex        =   10
         Top             =   615
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   5741
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS295V2.frx":0000
         FormatStyle(2)  =   "frmEMSS295V2.frx":015C
         FormatStyle(3)  =   "frmEMSS295V2.frx":020C
         FormatStyle(4)  =   "frmEMSS295V2.frx":02C0
         FormatStyle(5)  =   "frmEMSS295V2.frx":0398
         FormatStyle(6)  =   "frmEMSS295V2.frx":0450
         FormatStyle(7)  =   "frmEMSS295V2.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS295V2.frx":0550
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   285
         Left            =   6375
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   120
         TabIndex        =   26
         Top             =   6120
         Width           =   11355
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3360
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   60
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9450
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin VB.Label Label54 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   34
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label55 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   33
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label56 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2700
            TabIndex        =   32
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label57 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   31
            Top             =   60
            Width           =   555
         End
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   3540
         TabIndex        =   0
         Top             =   240
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Left            =   6735
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   240
         Width           =   2805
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
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Left            =   5685
         TabIndex        =   1
         Top             =   240
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   435
         Left            =   120
         TabIndex        =   63
         Top             =   3960
         Width           =   4845
         _ExtentX        =   8546
         _ExtentY        =   767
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
      Begin EMS.SmartTextBox txtTotalRentEst 
         Height          =   315
         Left            =   9420
         TabIndex        =   67
         TabStop         =   0   'False
         Top             =   3930
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   64
         Enabled         =   0   'False
         InputStyle      =   2
         MaxValue        =   99999999999
         MaxLength       =   17
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประมาณการรวมทั้งศูนย์ฯ"
         Height          =   195
         Index           =   16
         Left            =   7140
         TabIndex        =   68
         Top             =   3960
         Width           =   2190
      End
      Begin VB.Label lblorg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4380
         TabIndex        =   40
         Top             =   240
         Width           =   1260
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   2475
         TabIndex        =   25
         Top             =   240
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   18
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ส่งส่วนกลาง"
      Height          =   375
      Left            =   6870
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelAppr 
      Caption         =   "ยกเลิกส่งส่วนกลาง"
      Height          =   375
      Left            =   6870
      TabIndex        =   9
      Top             =   6720
      Width           =   1575
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   23
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS295_V2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS295_V2"
Private Const SCREEN_ID = "EMSS295"
Private Const TITLE_NAME = "การประมาณการรายได้ค่าเช่าประจำปี"
Private mSCREEN_NO As String


Private iMode As Enum_ScrMode
Private BUDGET_EQUIP_TYPE As String
Private mlRowCount As Long
Private msData() As String
Private mGridEX As CGridEX
Private mArray As CgrdArray



Private Enum col
   SEQ = 0
   DOH_NO
   RENT_GROUP_CODE_DESC
   RENT_GROUP_NAME
   EQ_STATUS_NAME
   RENT_AMT_YEAR1
   RENT_AMT_YEAR2
   RENT_DESC
   TOTAL_RENT
   EST_RENT_AMT
   EST_UTILIZATION
   
   DOH_ID
   RENT_EST_D_ID
   MIN_HOUR
   RATE_BOOK_TYPE
   RATE_DOC_NO
   MONTH_RATE_STEP
   STEP_NO
   RENT_GROUP_CODE
   RENT_TYPE_NAME
   RENT_TYPE_CODE
   RENT_RATE
   Remark
   EQ_TYPE_CODE
   STD_TIME
   RENT_MONTHS
   RENT_WEEKS
   RENT_DAYS
   RENT_HOURS
   count
End Enum
Private Status As String
Private mDoc_org_id As String
Private Org_ID As String
Private mRentEstId As String
Private Org_Center As String

Private Function FormatTotalRent(sMonth As String, sWeek As String, sDay As String, sHour As String) As String
On Error GoTo ErrHandle

Dim output As String
   
   output = ""
   If val(sMonth) > 0 Then output = output & sMonth & " เดือน "
   If val(sWeek) > 0 Then output = output & sWeek & " สัปดาห์ "
   If val(sDay) > 0 Then output = output & sDay & " วัน "
   If val(sHour) > 0 Then output = output & sHour & " ชั่วโมง "


   FormatTotalRent = output


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatTotalRent")
   Err.Raise gErrhandler.LastErrNo, "FormatTotalRent", gErrhandler.LastErrMsg
End Function
Private Sub cboReportName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtReporterPos.Text = cboReportName.Text2
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReportName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReportName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReporterPos.Text = cboReportName.Text2
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReportName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

'C:  แก้ไขสถานะเป็นส่งส่วนกลาง (ต้องการส่งส่วนกลาง)
'O:  แก้ไขสถานะเป็นจัดทำข้อมูล (ต้องการยกเลิกส่งส่วนกลาง)


   If MsgBox(GetMsg(state_Data_Confirm, "ปรับสภาพ", sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not UpdateStatus("C") Then GoTo BEFORE_EXIT
   Call GetBUDGET_YEAR
   mLock.UnlockUI


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

'C:  แก้ไขสถานะเป็นส่งส่วนกลาง (ต้องการส่งส่วนกลาง)
'O:  แก้ไขสถานะเป็นจัดทำข้อมูล (ต้องการยกเลิกส่งส่วนกลาง)
   If MsgBox(GetMsg(state_Data_Confirm, "ยกเลิกปรับสภาพ", sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not UpdateStatus("O") Then GoTo BEFORE_EXIT
   Call GetBUDGET_YEAR
   mLock.UnlockUI


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

Call ClickCalendar(mskDate)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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

   Call MycmdDelete_Click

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
Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   Call ClearField
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SetButton_HaveData
   
   
   mLock.UnlockUI


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub
Private Function Validate_Grid() As Boolean
On Error GoTo ErrHandle
   Validate_Grid = False
   
   If txtRentMonth.Text = "" And txtRentWeek.Text = "" And txtRentDay.Text = "" And txtRentDay.Text = "" And txtRentHour.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนที่เช่า อย่างน้อย 1 รายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtRentMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If val(UnFormat_Number(txtRentHour.Text)) > val(UnFormat_Number(txtStdTime.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนที่เช่า (ชั่วโมง)", " [ต้องไม่เกินชั่วโมงมาตรฐาน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtRentHour.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
      
   Validate_Grid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Grid")
   Err.Raise gErrhandler.LastErrNo, "Validate_Grid", gErrhandler.LastErrMsg
End Function
Private Function UpdateGrid() As Boolean
On Error GoTo ErrHandle
Dim row As Long
Dim estUti As String
Dim estAmt As String

   
   row = GridData.row

   
   If Not E2_CalRentEstimate(estAmt, estUti) Then GoTo BEFORE_EXIT
   
   mArray(row, col.RENT_MONTHS) = UnFormat_Number(txtRentMonth.Text, 0)
   mArray(row, col.RENT_WEEKS) = UnFormat_Number(txtRentWeek.Text, 0)
   mArray(row, col.RENT_DAYS) = UnFormat_Number(txtRentDay.Text, 0)
   mArray(row, col.RENT_HOURS) = UnFormat_Number(txtRentHour.Text, 0)

   mArray(row, col.TOTAL_RENT) = FormatTotalRent(txtRentMonth.Text, txtRentWeek.Text, txtRentDay.Text, txtRentHour.Text)
   
   mArray(row, col.EST_RENT_AMT) = Format_Number(estAmt)
   mArray(row, col.EST_UTILIZATION) = Format_Number(estUti, 2)
   
   
   mArray(row, col.Remark) = txtRemark.Text
   
   mGridEX.RefreshRowIndex (row)

   
   UpdateGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateGrid")
   Err.Raise gErrhandler.LastErrNo, "UpdateGrid", gErrhandler.LastErrMsg
End Function
Private Function E2_CalRentEstimate(estAmt As String, estUti As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim row As Long
E2_CalRentEstimate = False
   
   row = GridData.row
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSASc, pSASD, "STD_TIME", UnFormat_Number(mArray(row, col.STD_TIME), 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MIN_HOUR", UnFormat_Number(mArray(row, col.MIN_HOUR), 0)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mArray(row, col.DOH_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE", mArray(row, col.RENT_TYPE_CODE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_RATE", UnFormat_Number(mArray(row, col.RENT_RATE))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_MONTHS", UnFormat_Number(txtRentMonth.Text, 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_WEEKS", UnFormat_Number(txtRentWeek.Text, 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_DAYS", UnFormat_Number(txtRentDay.Text, 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_HOURS", UnFormat_Number(txtRentHour.Text, 0)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_CalRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT


   estAmt = gSASc.SASDGetValue(rcode, "EST_RENT_AMT")
   estUti = gSASc.SASDGetValue(rcode, "EST_UTILIZATION")
   
E2_CalRentEstimate = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E2_CalRentEstimate")
   Err.Raise gErrhandler.LastErrNo, "E2_CalRentEstimate", gErrhandler.LastErrMsg
End Function
Private Sub cmdDetailEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 
   If Not Validate_Grid Then GoTo BEFORE_EXIT
   If Not UpdateGrid Then GoTo BEFORE_EXIT
   Call FocusGrid
   Call SumEstGrid
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
   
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

Private Sub MycmdFlag_Click()
On Error GoTo ErrHandle


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdFlag_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdFlag_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Dim mvsp As SVSP
   Dim clsRep As clsRptEMSS295
   Set clsRep = New clsRptEMSS295

   Load frmPreview
   Set mvsp = frmPreview.mSVSP

   Set clsRep.clsReport_VSPrinter = mvsp
   Call CloneCGridArray(mArray, tmpArray)
   Set clsRep.aData = tmpArray
   clsRep.Org_Code = mskOrg_code.Text
   clsRep.ORG_NAME = txtOrg_name.Text
   clsRep.ReporterDate = mskDate.Text
   clsRep.ReporterName = cboReportName.Text
   clsRep.ReporterPos = txtReporterPos.Text
   clsRep.BudgetYear = txtBudgetYear.Text
   
   If clsRep.Previews(0) Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   End If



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
   
   Call MycmdSave_Click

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
Private Sub MycmdSave_Click()
On Error GoTo ErrHandle
      
   If Not Validate_Data Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   Call GetBUDGET_YEAR
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MyCmdSave_Click", gErrhandler.LastErrMsg
End Sub
Private Sub GetBUDGET_YEAR(Optional serviceOPtion As String)
On Error GoTo ErrHandle
Dim errcode As Long
Dim pMsgDetail As String
   If Not cBoolTag(cmdSearch.tag) Then GoTo BEFORE_EXIT
         
   If serviceOPtion = "" Then serviceOPtion = "2"
   
   If Not LoadData(serviceOPtion, errcode, pMsgDetail) Then
      If errcode = RET_DATA_NOT_FOUND Then
         If MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            cmdAdd.Visible = False
            cmdAdd.Enabled = False
            GoTo BEFORE_EXIT
         End If
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         iMode = Add
         GoTo BEFORE_EXIT
      Else
         iMode = initial
      End If
      Call ClearFieldNonHeader
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   Else
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
     
   End If
   
   If mDoc_org_id <> gUser.Org_ID Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdApprove.Enabled = False
   End If
   
   
   
   mLock.UnlockUI
   txtBudgetYear.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBUDGET_YEAR")
   Err.Raise gErrhandler.LastErrNo, "GetBUDGET_YEAR", gErrhandler.LastErrMsg
End Sub
Private Sub cmdOrg_id_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS229
   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"

   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   Org_ID = frm.gORG_ID
   mskOrg_code.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
   txtOrg_name.Text = frm.gORG_NAME
   Org_ID = frm.gORG_ID
   mLock.UnlockUI
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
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
   
   Dim frm As frmEMSS296
   Set frm = New frmEMSS296
   
      frm.Show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtBudgetYear.Text = frm.BudgetYear
   mskOrg_code.Text = frm.orgCode
   txtOrg_name.Text = frm.orgName
   Org_ID = frm.orgId
   mRentEstId = frm.RENT_EST_ID
   
   Call GetBUDGET_YEAR("1")
   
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
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   cmdApprove.tag = "SEND"
   cmdCancelAppr.tag = "CANCEL_SEND"
   cmdSearch.tag = "SEARCH"
   
   
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   BUDGET_EQUIP_TYPE = gSelectBudget
   Org_Center = gUser.Org_Center
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SetButton_HaveData
   
   
   
   cboReportName.Clone = gCboOfficer
   cboReportName.LockLevel = cbsOffice
   
   mskOrg_code.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg_name.Text = gUser.ORG_NAME
   Org_ID = gUser.Org_ID
   If gUser.Org_Center <> "Y" Then
      mskOrg_code.Enabled = False
      cmdOrg_id.Enabled = False
   End If
   Call setTab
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
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not LoadDataDOH("1") Then
      Call ClearField
      iMode = initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData("1") Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   cmdAdd.Visible = False
   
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
Private Function bCheck_Condition() As Boolean
   
   bCheck_Condition = False

   bCheck_Condition = True
   
End Function
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      iMode = initial
      Call ClearField
   Else
      iMode = Ready
      Call GetBUDGET_YEAR
   End If
   
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   cmdAdd.Visible = False
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   cmdApprove.Enabled = False
   cmdCancelAppr.Enabled = False
   cmdApprove.Visible = False
   cmdCancelAppr.Visible = False
   
   mLock.UnlockUI
   Call stbDetail.Click_Tab(0)
   txtRentMonth.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS295 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub InitGrid()
 On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim bYear As String
Dim detail As String
   Call Grid_Init_Default(GridData, False, True, True)
   
   bYear = txtBudgetYear.Text
   detail = txtCreateDate.Text
   If detail <> "" Then
      
      detail = " เดือน ต.ค." & IIf(Mid(detail, 4, 2) <> "10", " - " & ShortMonthTH(val(Mid(detail, 4, 2))), "")
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่า ปี " & IIf(bYear <> "", val(bYear) - 2, ""), 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่า ปี " & IIf(bYear <> "", val(bYear) - 1, "") & detail, 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราค่าเช่า", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "จำนวนต่อปี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ(บาท)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION จากการประมาณการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "DOHID", 3, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "EST_D_ID", 3, jgexAlignLeft, , , False)
   

   m_TotalWidth = 23

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth)
   Call mArray.init(col.count)
   Call mGridEX.InitObject(GridData, mArray, , False)
   
   GridData.Columns(col.SEQ + 1).Width = 810
   GridData.Columns(col.DOH_NO + 1).Width = 1995
   
   GridData.Columns(1).Width = 810
   GridData.Columns(2).Width = 1995
   GridData.Columns(3).Width = 915
   GridData.Columns(4).Width = 1935
   GridData.Columns(5).Width = 1485
   GridData.Columns(6).Width = 1700
   GridData.Columns(7).Width = 1700
   GridData.Columns(8).Width = 1755
   GridData.Columns(9).Width = 1785
   GridData.Columns(10).Width = 2025
   GridData.Columns(11).Width = 2265
   GridData.Columns(12).Width = 1485
   GridData.Columns(13).Width = 1485
   
   
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

   GridData.AllowEdit = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Function LoadData(servieOption As String, Optional ByRef errcode As Long, Optional pMsgDetail As String = "") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long
Dim rowCount As Long: Dim sData As String
Dim pData() As String
Dim BudgetYear As String
Dim pCode As String
Dim cls As clsPipeData
Dim strTEMP As String
Dim i As Long
Dim totalRentEst As Double
   mArray.Clear
   
   LoadData = False
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtBudgetYear.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   
   BudgetYear = Trim$(txtBudgetYear.Text)
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", BudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_EST_ID", mRentEstId) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", servieOption) Then GoTo BEFORE_EXIT
   '1 : Get by ID
   '2 : Get by BudgetEquipType & BudgetYear & OrgId
 If Not CallService(gSASc, "E2_GetRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
 
   If servieOption = "2" Then
      pCode = SASDGetValue(gSASc, rcode, "RET_CODE")
      If pCode = CStr(RET_DATA_NOT_FOUND) Then
         pMsgDetail = " การประมาณการรายได้ค่าเช่า ปีงบประมาณ " & txtBudgetYear.Text & " ต้องการจัดทำบัญชีหรือไม่"
      Else
         pMsgDetail = ""
      End If
      errcode = pCode
   End If
   
   
  
   'Check data
   If pCode <> CStr(RET_DATA_NOT_FOUND) Then
      If Not SASDShow_Return_Get(gSASc, rcode, 0, , , pMsgDetail) Then
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         GoTo BEFORE_EXIT
      End If
   End If
   mRentEstId = SASDGetValue(gSASc, rcode, "RENT_EST_ID")
   Status = SASDGetValue(gSASc, rcode, "RENT_EST_STATUS")
   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   mDoc_org_id = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtCreateUser.Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))
   Call InitGrid
   cboReportName.Text = SASDGetValue(gSASc, rcode, "REPORTER_NAME")
   txtReporterPos.Text = SASDGetValue(gSASc, rcode, "REPORTER_POS")
   If SASDGetValue(gSASc, rcode, "REPORTER_DATE") <> "" Then
      mskDate.Text = ThaiDate(SASDGetValue(gSASc, rcode, "REPORTER_DATE"))
   Else
      mskDate.Text = gConstMskDate
   End If
   '19/10/2004
   

   rowCount = val(sData)
   If rowCount <= 1 Then GoTo BEFORE_EXIT
   
   ReDim pData(col.count - 1) As String
   
   Set cls = New clsPipeData


   If Not cls.init(gSASc, ColumnPipe, rowCount, col.count, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(col.RENT_RATE, "RENT_RATE")
   Call cls.SetValue(col.EST_RENT_AMT, "EST_RENT_AMT")
   Call cls.SetValue(col.EST_UTILIZATION, "EST_UTILIZATION")
   Call cls.SetValue(col.Remark, "REMARK")
   Call cls.SetValue(col.DOH_ID, "DOH_ID")
   Call cls.SetValue(col.DOH_NO, "DOH_NO")
   Call cls.SetValue(col.EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(col.RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(col.RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(col.STD_TIME, "STD_TIME")
   Call cls.SetValue(col.MIN_HOUR, "MIN_HOUR")
   Call cls.SetValue(col.EQ_STATUS_NAME, "EQ_STATUS_NAME")
   Call cls.SetValue(col.RENT_AMT_YEAR1, "RENT_AMT_YEAR1")
   Call cls.SetValue(col.RENT_AMT_YEAR2, "RENT_AMT_YEAR2")
   Call cls.SetValue(col.RENT_MONTHS, "RENT_MONTHS")
   Call cls.SetValue(col.RENT_WEEKS, "RENT_WEEKS")
   Call cls.SetValue(col.RENT_DAYS, "RENT_DAYS")
   Call cls.SetValue(col.RENT_HOURS, "RENT_HOURS")
   Call cls.SetValue(col.RENT_TYPE_CODE, "RENT_TYPE_CODE")
   Call cls.SetValue(col.RATE_BOOK_TYPE, "RATE_BOOK_TYPE")
   Call cls.SetValue(col.RATE_DOC_NO, "RATE_DOC_NO")
   Call cls.SetValue(col.MONTH_RATE_STEP, "MONTH_RATE_STEP")
   Call cls.SetValue(col.RENT_EST_D_ID, "RENT_EST_D_ID")
   Call cls.SetValue(col.STEP_NO, "STEP_NO")

   For i = 1 To rowCount
      pData(col.SEQ) = i
      pData(col.DOH_ID) = cls.GetValue(col.DOH_ID)
      pData(col.DOH_NO) = Format_Machine(cls.GetValue(col.DOH_NO))
      pData(col.RENT_EST_D_ID) = cls.GetValue(col.RENT_EST_D_ID)
      pData(col.EQ_TYPE_CODE) = cls.GetValue(col.EQ_TYPE_CODE)
      pData(col.RENT_GROUP_CODE) = cls.GetValue(col.RENT_GROUP_CODE)
      pData(col.RENT_GROUP_NAME) = cls.GetValue(col.RENT_GROUP_NAME)
      pData(col.STD_TIME) = cls.GetValue(col.STD_TIME)
      pData(col.MIN_HOUR) = cls.GetValue(col.MIN_HOUR)
      pData(col.EQ_STATUS_NAME) = cls.GetValue(col.EQ_STATUS_NAME)
      pData(col.RENT_AMT_YEAR1) = Format_Number(cls.GetValue(col.RENT_AMT_YEAR1))
      pData(col.RENT_AMT_YEAR2) = Format_Number(cls.GetValue(col.RENT_AMT_YEAR2))
      pData(col.RATE_BOOK_TYPE) = cls.GetValue(col.RATE_BOOK_TYPE)
      pData(col.RATE_DOC_NO) = cls.GetValue(col.RATE_DOC_NO)
      pData(col.MONTH_RATE_STEP) = cls.GetValue(col.MONTH_RATE_STEP)
      pData(col.STEP_NO) = cls.GetValue(col.STEP_NO)
      pData(col.RENT_TYPE_CODE) = cls.GetValue(col.RENT_TYPE_CODE)
      pData(col.RENT_TYPE_NAME) = GetEquipRentTypeName(pData(col.RENT_TYPE_CODE))
      pData(col.RENT_RATE) = Format_Number(cls.GetValue(col.RENT_RATE))
      pData(col.EST_RENT_AMT) = cls.GetValue(col.EST_RENT_AMT)
      pData(col.EST_UTILIZATION) = Format_Number(cls.GetValue(col.EST_UTILIZATION), , False)
      pData(col.Remark) = cls.GetValue(col.Remark)
      pData(col.RENT_MONTHS) = FormatNumberEx(cls.GetValue(col.RENT_MONTHS), 0)
      pData(col.RENT_WEEKS) = FormatNumberEx(cls.GetValue(col.RENT_WEEKS), 0)
      pData(col.RENT_DAYS) = FormatNumberEx(cls.GetValue(col.RENT_DAYS), 0)
      pData(col.RENT_HOURS) = FormatNumberEx(cls.GetValue(col.RENT_HOURS), 0)
   
   
      pData(col.RENT_GROUP_CODE_DESC) = pData(col.EQ_TYPE_CODE) & "-" & pData(col.RENT_GROUP_CODE)
      pData(col.TOTAL_RENT) = FormatTotalRent(pData(col.RENT_MONTHS), pData(col.RENT_WEEKS), pData(col.RENT_DAYS), pData(col.RENT_HOURS))
      pData(col.EST_RENT_AMT) = IIf(pData(col.TOTAL_RENT) <> "", Format_Number(pData(col.EST_RENT_AMT)), "")
      pData(col.RENT_DESC) = IIf(pData(col.RENT_TYPE_NAME) <> "", pData(col.RENT_RATE) & "/" & pData(col.RENT_TYPE_NAME), "")
      If pData(col.TOTAL_RENT) = "" Then pData(col.EST_UTILIZATION) = ""
      totalRentEst = totalRentEst + UnFormat_Number(pData(col.EST_RENT_AMT))
      
      
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   
   txtTotalRentEst.Text = Format_Number(totalRentEst)
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer

   Validate_Data = False
      
   Set cls = New clsValidateCboOfficer
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskOrg_code, True) Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      mskOrg_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboReportName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้รายงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      cboReportName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtReporterPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้รายงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      txtReporterPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboReportName)
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   If Not Validate_Date(mskDate.Text, True, , "วันที่รายงาน", , False) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(1)
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function
Private Sub ClearFieldNonHeader()
On Error GoTo ErrHandle
   Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.Name <> txtBudgetYear.Name And obj.Name <> txtOrg_name.Name Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.TextClear
      End If
      If (TypeOf obj Is MaskEdBox) And obj.Name <> mskOrg_code.Name Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   
   mArray.Clear
   mGridEX.Rebind
   
   Status = ""
   mRentEstId = ""
    
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
  
   
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.TextClear
      End If
      If (TypeOf obj Is MaskEdBox) Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   
   Status = ""
   mRentEstId = ""
   
   mskOrg_code.Text = Format_Org(gUser.ORG_FULLCODE)
   Org_ID = gUser.Org_ID
   txtOrg_name.Text = gUser.ORG_NAME
   
   mArray.Clear
   mGridEX.Rebind
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub EnableControl(value As Boolean)
On Error GoTo ErrHandle
   
   txtRentDay.Locked = Not value
   txtRentHour.Locked = Not value
   txtRentMonth.Locked = Not value
   txtRentWeek.Locked = Not value
   txtRemark.Locked = Not value
   cmdDetailEdit.Enabled = value
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   Err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub
Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtBudgetYear.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = False
            End If
            
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            
         Next obj
         cmdAdd.Visible = False
         cmdApprove.Enabled = False
         cmdApprove.Visible = False
         cmdCancelAppr.Visible = False
         cmdDate.Enabled = False
         txtBudgetYear.Enabled = True
         txtBudgetYear.Locked = False
         mskOrg_code.Enabled = True And (gUser.Org_Center = "Y")
         cmdOrg_id.Enabled = True And (gUser.Org_Center = "Y")
         Call EnableControl(False)
         mskDate.Enabled = False
      Case Add
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
 
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
         Next obj
         cmdDate.Enabled = True
         mskDate.Enabled = True
         txtBudgetYear.Locked = True
         mskOrg_code.Enabled = False
         cmdOrg_id.Enabled = False
         cmdApprove.Visible = False
         Call EnableControl(True)
      Case edit
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False

            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
            
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
         Next obj
         cmdDate.Enabled = True
         mskDate.Enabled = True
         txtBudgetYear.Locked = True
         mskOrg_code.Enabled = False
         cmdOrg_id.Enabled = False
         cmdApprove.Visible = False
         Call EnableControl(True)
      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
   
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
         Next obj
         cmdAdd.Visible = False
         cmdDate.Enabled = False
         txtBudgetYear.Enabled = True
         txtBudgetYear.Locked = False
         mskOrg_code.Enabled = True And (gUser.Org_Center = "Y")
         cmdOrg_id.Enabled = True And (gUser.Org_Center = "Y")
         mskDate.Enabled = False
         cmdApprove.Visible = False
         Call EnableControl(False)
   End Select
   Call ChkMode
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Sub SetButton_HaveData()
On Error GoTo ErrHandle

   If mArray.ItemCount > 0 Then
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdAdd.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_HaveData")
   Err.Raise gErrhandler.LastErrNo, "SetButton_HaveData", gErrhandler.LastErrMsg
End Sub

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_InsRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function
Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_UpdRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sROWS As Long
Dim i As Long
Dim sYear As String
Dim rentAmt As String
Dim Remark As String
Dim reportName As String
Dim reportPos As String
Dim reportDate As String
Dim DOHNO As String
Dim DOHID As String
Dim rentEstDId As String

Input_InsVarData = False

   sROWS = 0
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 1 To mArray.ItemCount
      
      DOHID = mArray(i, col.DOH_ID)
      rentEstDId = mArray(i, col.RENT_EST_D_ID)
      Remark = mArray(i, col.Remark)
      If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", Remark, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_EST_D_ID", rentEstDId, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_MONTHS", mArray(i, col.RENT_MONTHS), sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_WEEKS", mArray(i, col.RENT_WEEKS), sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_DAYS", mArray(i, col.RENT_DAYS), sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_HOURS", mArray(i, col.RENT_HOURS), sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EST_RENT_AMT", UnFormat_Number(mArray(i, col.EST_RENT_AMT)), sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EST_UTILIZATION", UnFormat_Number(mArray(i, col.EST_UTILIZATION), 2), sROWS) Then GoTo BEFORE_EXIT

      sROWS = sROWS + 1
   Next i

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", sROWS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_EST_ID", mRentEstId) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "REPORTER_NAME", Trim$(cboReportName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORTER_POS", Trim$(txtReporterPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORTER_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT


   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sBUDGET_YEAR As String

DeleteData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "RENT_EST_ID", mRentEstId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT



   If Not CallService(gSASc, "E2_DelRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Function UpdateStatus(serviceOPtion As String) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sAUDIT_ID As String

UpdateStatus = False


   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_EST_ID", mRentEstId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", serviceOPtion) Then GoTo BEFORE_EXIT

'C:  แก้ไขสถานะเป็นส่งส่วนกลาง (ต้องการส่งส่วนกลาง)
'O:  แก้ไขสถานะเป็นจัดทำข้อมูล (ต้องการยกเลิกส่งส่วนกลาง)



   If Not CallService(gSASc, "E2_UpdStatusRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Run_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

UpdateStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateStatus")
   Err.Raise gErrhandler.LastErrNo, "UpdateStatus", gErrhandler.LastErrMsg
End Function



Private Sub GridData_DblClick()
On Error GoTo ErrHandle
   If iMode <> edit Then GoTo BEFORE_EXIT
   
   If mArray(GridData.row, col.RENT_DESC) = "" Then
      cmdDetailEdit.Enabled = False
      GoTo BEFORE_EXIT
   Else
      cmdDetailEdit.Enabled = True
   End If
   
   
   mLock.UnlockUI
   txtRentMonth.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_Change()
On Error GoTo ErrHandle
   
   
   Org_ID = ""
   txtOrg_name.Text = ""
   
   If iMode = Ready Then
      Call ClearGrid
      iMode = initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sOrgCode As String
   Dim sOrgSubCode As String
   Dim sOrgname As String
   Dim sOrgId As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg(sOrgCode, sOrgSubCode, sOrgId, sOrgname, mskOrg_code.Text) Then GoTo BEFORE_EXIT
   
   mskOrg_code.Text = sOrgCode & "-" & sOrgSubCode
   txtOrg_name.Text = sOrgname
   Org_ID = sOrgId
   If Len(Trim$(txtBudgetYear.Text)) <> 4 Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call GetBUDGET_YEAR
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call ClearFieldNonHeader
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtBudgetYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtBudgetYear)

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadDataDOH(servieOption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long
Dim rowCount As Long: Dim sData As String
Dim pData() As String
Dim i As Long
Dim BudgetYear As String
Dim cls As clsPipeData
Dim strTEMP As String

   mArray.Clear
   mGridEX.Rebind


   LoadDataDOH = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_InsRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   mRentEstId = SASDGetValue(gSASc, rcode, "RENT_EST_ID")
   
   LoadDataDOH = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataDOH")
   Err.Raise gErrhandler.LastErrNo, "LoadDataDOH", gErrhandler.LastErrMsg
End Function
Private Sub ChkMode()
On Error GoTo ErrHandle

   Select Case Status
       Case "":
         cmdApprove.Enabled = False
         cmdApprove.Visible = False
         cmdCancelAppr.Visible = False
       Case "O":
         cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
         cmdApprove.Visible = True
         cmdCancelAppr.Enabled = False
         cmdCancelAppr.Visible = False
       Case "C":
         cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
         cmdCancelAppr.Visible = True
         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
   End Select
   
   If gUser.Org_ID <> Org_ID Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdApprove.Enabled = False
      cmdCancelAppr.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkMode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If mskOrg_code.Text = gConstOrgFormat Then
      mLock.UnlockUI
      mskOrg_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call GetBUDGET_YEAR
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub setTab()
On Error GoTo ErrHandle

Dim i As Long
   stbDetail.ZOrder (1)
   stbDetail.AddMenu "รายละเอียด"
   stbDetail.AddMenu "ลงชื่อ"
   stbDetail.ShowMenu
   
   For i = 0 To fraTab.count - 1
      fraTab(i).Visible = False
      fraTab(i).BackColor = COLOR_TAB_PANEL
      fraTab(i).Top = 4290
      fraTab(i).Width = 11505
      fraTab(i).Left = 120
      fraTab(i).Height = 1755
   Next

   Call stbDetail.Click_Tab(0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub
Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle
Dim i As Long

   fraTab(Index).Visible = True
   For i = 0 To fraTab.count - 1
      If Index <> i Then
         fraTab(i).Visible = False
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub FocusGrid()
On Error GoTo ErrHandle
Dim row As Long
   row = GridData.row
   If mArray.ItemCount <= 0 Or row < 1 Then GoTo BEFORE_EXIT
   If mArray(row, col.RENT_DESC) = "" Then
      cmdDetailEdit.Enabled = False
   Else
      cmdDetailEdit.Enabled = True And iMode = edit
   End If
   txtRateDocNo.Text = mArray(row, col.RATE_DOC_NO)
   txtRateBookType.Text = mArray(row, col.RENT_TYPE_NAME)
   txtMonthRateStep.Text = mArray(row, col.MONTH_RATE_STEP)
   txtStepNo.Text = mArray(row, col.STEP_NO)
   txtRentMonth.Text = mArray(row, col.RENT_MONTHS)
   txtRentWeek.Text = mArray(row, col.RENT_WEEKS)
   txtRentDay.Text = mArray(row, col.RENT_DAYS)
   txtRentHour.Text = mArray(row, col.RENT_HOURS)
   txtRemark.Text = mArray(row, col.Remark)
   txtEstRentAmt.Text = mArray(row, col.EST_RENT_AMT)
   txtEstUtilization.Text = mArray(row, col.EST_UTILIZATION)
   txtStdTime.Text = mArray(row, col.STD_TIME)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub


Private Function GetEquipRentTypeName(ByVal sRentTypeCode As String) As String
   Select Case sRentTypeCode
      Case "M": GetEquipRentTypeName = "รายเดือน"
      Case "W": GetEquipRentTypeName = "รายสัปดาห์"
      Case "D": GetEquipRentTypeName = "รายวัน"
      Case "H": GetEquipRentTypeName = "รายชั่วโมง"
   End Select
End Function



Private Sub SumEstGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim totalEstRent As Double
   
   For i = 1 To mArray.ItemCount
      totalEstRent = totalEstRent + UnFormat_Number(mArray(i, col.EST_RENT_AMT))
   Next i
   
   txtTotalRentEst.Text = Format_Number(totalEstRent)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumEstGrid")
   Err.Raise gErrhandler.LastErrNo, "SumEstGrid", gErrhandler.LastErrMsg
End Sub
