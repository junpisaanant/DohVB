VERSION 5.00
Object = "{8FF4C5A0-1A0C-11D4-9A1F-EF40A7BBFB28}#1.0#0"; "VSVPort7.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS295 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog ExportFromCsv 
      Left            =   8490
      Top             =   6720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ส่งส่วนกลาง"
      Height          =   375
      Left            =   6870
      TabIndex        =   74
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelAppr 
      Caption         =   "ยกเลิกส่งส่วนกลาง"
      Height          =   375
      Left            =   6870
      TabIndex        =   75
      Top             =   6720
      Width           =   1575
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   5490
      TabIndex        =   73
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำ"
      Height          =   375
      Left            =   0
      TabIndex        =   69
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   70
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2745
      TabIndex        =   71
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4110
      TabIndex        =   72
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   76
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   80
      Top             =   0
      Width           =   11715
      Begin VSViewPort7LibCtl.VSViewPort VSViewPort1 
         Height          =   2175
         Left            =   240
         Negotiate       =   -1  'True
         TabIndex        =   100
         Top             =   3840
         Width           =   11265
         _cx             =   19870
         _cy             =   3836
         Appearance      =   1
         BorderStyle     =   1
         Enabled         =   -1  'True
         MousePointer    =   0
         BackColor       =   -2147483633
         AutoScroll      =   -1  'True
         VirtualWidth    =   1000
         VirtualHeight   =   1000
         LargeChangeHorz =   300
         LargeChangeVert =   300
         SmallChangeHorz =   100
         SmallChangeVert =   100
         Track           =   0   'False
         MouseScroll     =   -1  'True
         ProportionalBars=   -1  'True
         FocusTrack      =   -1  'True
         FocusMarginLeft =   0
         FocusMarginTop  =   0
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   12
            Left            =   0
            TabIndex        =   235
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   10
               Left            =   9240
               TabIndex        =   60
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   10
               Left            =   3000
               TabIndex        =   56
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   10
               Left            =   3000
               TabIndex        =   236
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   10
               Left            =   7755
               TabIndex        =   237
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   10
               Left            =   4560
               TabIndex        =   57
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
               Index           =   10
               Left            =   6330
               TabIndex        =   58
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
               Index           =   10
               Left            =   7740
               TabIndex        =   59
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "สิงหาคม"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   10
               Left            =   120
               TabIndex        =   246
               Top             =   240
               Width           =   690
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   118
               Left            =   1710
               TabIndex        =   245
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   117
               Left            =   4080
               TabIndex        =   244
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   116
               Left            =   6075
               TabIndex        =   243
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   115
               Left            =   1275
               TabIndex        =   242
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   112
               Left            =   5160
               TabIndex        =   241
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   111
               Left            =   6870
               TabIndex        =   240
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
               Index           =   110
               Left            =   8370
               TabIndex        =   239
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
               Index           =   109
               Left            =   5100
               TabIndex        =   238
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   710
            Index           =   14
            Left            =   0
            TabIndex        =   261
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   12
               Left            =   9240
               TabIndex        =   5
               Top             =   200
               Width           =   1695
            End
            Begin EMS.SmartTextBox txtEstCostAmt 
               Height          =   315
               Left            =   6420
               TabIndex        =   4
               Top             =   240
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   64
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
            Begin EMS.SmartTextBox txtRemark 
               Height          =   315
               Left            =   1260
               TabIndex        =   3
               Top             =   240
               Width           =   3135
               _ExtentX        =   5530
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
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               Height          =   195
               Index           =   4
               Left            =   480
               TabIndex        =   264
               Top             =   270
               Width           =   675
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าซ่อมประมาณการ"
               Height          =   195
               Left            =   5040
               TabIndex        =   263
               Top             =   270
               Width           =   1335
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   8535
               TabIndex        =   262
               Top             =   300
               Width           =   285
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   11
            Left            =   0
            TabIndex        =   223
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   9
               Left            =   9240
               TabIndex        =   55
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   9
               Left            =   3000
               TabIndex        =   51
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   9
               Left            =   3000
               TabIndex        =   224
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   9
               Left            =   7755
               TabIndex        =   225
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   9
               Left            =   4560
               TabIndex        =   52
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
               Index           =   9
               Left            =   6330
               TabIndex        =   53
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
               Index           =   9
               Left            =   7740
               TabIndex        =   54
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรกฎาคม"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   9
               Left            =   120
               TabIndex        =   234
               Top             =   240
               Width           =   765
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   108
               Left            =   1710
               TabIndex        =   233
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   107
               Left            =   4080
               TabIndex        =   232
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   106
               Left            =   6075
               TabIndex        =   231
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   105
               Left            =   1275
               TabIndex        =   230
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   102
               Left            =   5160
               TabIndex        =   229
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   101
               Left            =   6870
               TabIndex        =   228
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
               Index           =   100
               Left            =   8370
               TabIndex        =   227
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
               Index           =   99
               Left            =   5100
               TabIndex        =   226
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   10
            Left            =   0
            TabIndex        =   211
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   8
               Left            =   9240
               TabIndex        =   50
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   8
               Left            =   3000
               TabIndex        =   46
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   8
               Left            =   3000
               TabIndex        =   212
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   8
               Left            =   7755
               TabIndex        =   213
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   8
               Left            =   4560
               TabIndex        =   47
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
               Index           =   8
               Left            =   6330
               TabIndex        =   48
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
               Index           =   8
               Left            =   7740
               TabIndex        =   49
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "มิถุนายน"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   8
               Left            =   120
               TabIndex        =   222
               Top             =   240
               Width           =   660
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   98
               Left            =   1710
               TabIndex        =   221
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   97
               Left            =   4080
               TabIndex        =   220
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   96
               Left            =   6075
               TabIndex        =   219
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   95
               Left            =   1275
               TabIndex        =   218
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   92
               Left            =   5160
               TabIndex        =   217
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   91
               Left            =   6870
               TabIndex        =   216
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
               Index           =   90
               Left            =   8370
               TabIndex        =   215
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
               Index           =   89
               Left            =   5100
               TabIndex        =   214
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   9
            Left            =   0
            TabIndex        =   199
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   7
               Left            =   9240
               TabIndex        =   45
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   7
               Left            =   3000
               TabIndex        =   41
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   7
               Left            =   3000
               TabIndex        =   200
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   7
               Left            =   7755
               TabIndex        =   201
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   7
               Left            =   4560
               TabIndex        =   42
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
               Index           =   7
               Left            =   6330
               TabIndex        =   43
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
               Index           =   7
               Left            =   7740
               TabIndex        =   44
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "พฤษภาคม"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   7
               Left            =   120
               TabIndex        =   210
               Top             =   240
               Width           =   810
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   88
               Left            =   1710
               TabIndex        =   209
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   87
               Left            =   4080
               TabIndex        =   208
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   86
               Left            =   6075
               TabIndex        =   207
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   85
               Left            =   1275
               TabIndex        =   206
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   82
               Left            =   5160
               TabIndex        =   205
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   81
               Left            =   6870
               TabIndex        =   204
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
               Index           =   80
               Left            =   8370
               TabIndex        =   203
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
               Index           =   79
               Left            =   5100
               TabIndex        =   202
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   8
            Left            =   0
            TabIndex        =   187
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   6
               Left            =   9240
               TabIndex        =   40
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   6
               Left            =   3000
               TabIndex        =   36
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   6
               Left            =   3000
               TabIndex        =   188
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   6
               Left            =   7755
               TabIndex        =   189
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   6
               Left            =   4560
               TabIndex        =   37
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
               Index           =   6
               Left            =   6330
               TabIndex        =   38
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
               Index           =   6
               Left            =   7740
               TabIndex        =   39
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เมษายน"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   6
               Left            =   120
               TabIndex        =   198
               Top             =   240
               Width           =   615
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   78
               Left            =   1710
               TabIndex        =   197
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   77
               Left            =   4080
               TabIndex        =   196
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   76
               Left            =   6075
               TabIndex        =   195
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   75
               Left            =   1275
               TabIndex        =   194
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   72
               Left            =   5160
               TabIndex        =   193
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   71
               Left            =   6870
               TabIndex        =   192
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
               Index           =   70
               Left            =   8370
               TabIndex        =   191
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
               Index           =   69
               Left            =   5100
               TabIndex        =   190
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   7
            Left            =   0
            TabIndex        =   175
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   5
               Left            =   9240
               TabIndex        =   35
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   5
               Left            =   3000
               TabIndex        =   31
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   5
               Left            =   3000
               TabIndex        =   176
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   5
               Left            =   7755
               TabIndex        =   177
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   5
               Left            =   4560
               TabIndex        =   32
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
               Index           =   5
               Left            =   6330
               TabIndex        =   33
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
               Index           =   5
               Left            =   7740
               TabIndex        =   34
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "มีนาคม"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   5
               Left            =   120
               TabIndex        =   186
               Top             =   240
               Width           =   570
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   68
               Left            =   1710
               TabIndex        =   185
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   67
               Left            =   4080
               TabIndex        =   184
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   66
               Left            =   6075
               TabIndex        =   183
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   65
               Left            =   1275
               TabIndex        =   182
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   62
               Left            =   5160
               TabIndex        =   181
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   61
               Left            =   6870
               TabIndex        =   180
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
               Index           =   60
               Left            =   8370
               TabIndex        =   179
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
               Index           =   59
               Left            =   5100
               TabIndex        =   178
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   6
            Left            =   0
            TabIndex        =   163
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   4
               Left            =   9240
               TabIndex        =   30
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   4
               Left            =   3000
               TabIndex        =   26
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   4
               Left            =   3000
               TabIndex        =   164
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   4
               Left            =   7755
               TabIndex        =   165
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   4
               Left            =   4560
               TabIndex        =   27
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
               Index           =   4
               Left            =   6330
               TabIndex        =   28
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
               Index           =   4
               Left            =   7740
               TabIndex        =   29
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กุมภาพันธ์"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   4
               Left            =   120
               TabIndex        =   174
               Top             =   240
               Width           =   795
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   58
               Left            =   1710
               TabIndex        =   173
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   57
               Left            =   4080
               TabIndex        =   172
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   56
               Left            =   6075
               TabIndex        =   171
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   55
               Left            =   1275
               TabIndex        =   170
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   52
               Left            =   5160
               TabIndex        =   169
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   51
               Left            =   6870
               TabIndex        =   168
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
               Index           =   50
               Left            =   8370
               TabIndex        =   167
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
               Index           =   49
               Left            =   5100
               TabIndex        =   166
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   5
            Left            =   0
            TabIndex        =   151
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   3
               Left            =   9240
               TabIndex        =   25
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   3
               Left            =   3000
               TabIndex        =   21
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   3
               Left            =   3000
               TabIndex        =   152
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   3
               Left            =   7755
               TabIndex        =   153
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   3
               Left            =   4560
               TabIndex        =   22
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
               Index           =   3
               Left            =   6330
               TabIndex        =   23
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
               Index           =   3
               Left            =   7740
               TabIndex        =   24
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "มกราคม"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   3
               Left            =   120
               TabIndex        =   162
               Top             =   240
               Width           =   660
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   48
               Left            =   1710
               TabIndex        =   161
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   47
               Left            =   4080
               TabIndex        =   160
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   46
               Left            =   6075
               TabIndex        =   159
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   45
               Left            =   1275
               TabIndex        =   158
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   42
               Left            =   5160
               TabIndex        =   157
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   41
               Left            =   6870
               TabIndex        =   156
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
               Index           =   40
               Left            =   8370
               TabIndex        =   155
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
               Index           =   39
               Left            =   5100
               TabIndex        =   154
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   4
            Left            =   0
            TabIndex        =   139
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   2
               Left            =   9240
               TabIndex        =   20
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   2
               Left            =   3000
               TabIndex        =   16
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   2
               Left            =   3000
               TabIndex        =   140
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   2
               Left            =   7755
               TabIndex        =   141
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   2
               Left            =   4560
               TabIndex        =   17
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
               Index           =   2
               Left            =   6330
               TabIndex        =   18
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
               Index           =   2
               Left            =   7740
               TabIndex        =   19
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ธันวาคม"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   2
               Left            =   120
               TabIndex        =   150
               Top             =   240
               Width           =   660
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   38
               Left            =   1710
               TabIndex        =   149
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   37
               Left            =   4080
               TabIndex        =   148
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   36
               Left            =   6075
               TabIndex        =   147
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   35
               Left            =   1275
               TabIndex        =   146
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   32
               Left            =   5160
               TabIndex        =   145
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   31
               Left            =   6870
               TabIndex        =   144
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
               Index           =   30
               Left            =   8370
               TabIndex        =   143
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
               Index           =   29
               Left            =   5100
               TabIndex        =   142
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   3
            Left            =   0
            TabIndex        =   128
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   1
               Left            =   9240
               TabIndex        =   15
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   1
               Left            =   3000
               TabIndex        =   11
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   1
               Left            =   3000
               TabIndex        =   129
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   1
               Left            =   7755
               TabIndex        =   130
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   1
               Left            =   4560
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
               Index           =   1
               Left            =   6330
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
               Index           =   1
               Left            =   7740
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "พฤศจิกายน"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   1
               Left            =   120
               TabIndex        =   138
               Top             =   240
               Width           =   885
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   28
               Left            =   1710
               TabIndex        =   137
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   27
               Left            =   4080
               TabIndex        =   136
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   26
               Left            =   6075
               TabIndex        =   135
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   24
               Left            =   1275
               TabIndex        =   134
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   21
               Left            =   5160
               TabIndex        =   133
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   20
               Left            =   6870
               TabIndex        =   132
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
               Index           =   15
               Left            =   8370
               TabIndex        =   131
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
               Index           =   14
               Left            =   5100
               TabIndex        =   79
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   2
            Left            =   0
            TabIndex        =   101
            Top             =   0
            Width           =   11450
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   0
               Left            =   3000
               TabIndex        =   6
               Top             =   240
               Width           =   975
            End
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   0
               Left            =   9240
               TabIndex        =   10
               Top             =   600
               Width           =   1695
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   0
               Left            =   3000
               TabIndex        =   106
               TabStop         =   0   'False
               Top             =   630
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   0
               Left            =   7755
               TabIndex        =   107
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   0
               Left            =   4560
               TabIndex        =   7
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
               Index           =   0
               Left            =   6330
               TabIndex        =   8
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
               Index           =   0
               Left            =   7740
               TabIndex        =   9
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
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "สัปดาห์"
               Height          =   195
               Index           =   10
               Left            =   5100
               TabIndex        =   115
               Top             =   300
               Width           =   480
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ชั่วโมง"
               Height          =   195
               Index           =   11
               Left            =   8370
               TabIndex        =   114
               Top             =   330
               Width           =   450
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   12
               Left            =   6870
               TabIndex        =   113
               Top             =   330
               Width           =   210
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   6
               Left            =   5160
               TabIndex        =   112
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   17
               Left            =   1275
               TabIndex        =   111
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   18
               Left            =   6075
               TabIndex        =   110
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   19
               Left            =   4080
               TabIndex        =   109
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   25
               Left            =   1710
               TabIndex        =   108
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตุลาคม"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   0
               Left            =   120
               TabIndex        =   102
               Top             =   240
               Width           =   555
            End
         End
         Begin VB.Frame fraTab 
            BackColor       =   &H00FFFFFF&
            Height          =   1050
            Index           =   13
            Left            =   0
            TabIndex        =   247
            Top             =   0
            Width           =   11450
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   375
               Index           =   11
               Left            =   9240
               TabIndex        =   65
               Top             =   600
               Width           =   1695
            End
            Begin VB.CheckBox chkFullMonth 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งเดือน"
               Height          =   315
               Index           =   11
               Left            =   3000
               TabIndex        =   61
               Top             =   240
               Width           =   975
            End
            Begin EMS.SmartTextBox txtEstRentAmtM 
               Height          =   315
               Index           =   11
               Left            =   3000
               TabIndex        =   248
               TabStop         =   0   'False
               Top             =   600
               Width           =   2085
               _ExtentX        =   3678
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
            Begin EMS.SmartTextBox txtEstUtiliZaTionM 
               Height          =   315
               Index           =   11
               Left            =   7755
               TabIndex        =   249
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
            Begin EMS.SmartTextBox txtRentWeek 
               Height          =   315
               Index           =   11
               Left            =   4560
               TabIndex        =   62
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
               Index           =   11
               Left            =   6330
               TabIndex        =   63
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
               Index           =   11
               Left            =   7740
               TabIndex        =   64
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
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กันยายน"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   11
               Left            =   120
               TabIndex        =   258
               Top             =   240
               Width           =   645
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนที่เช่า"
               Height          =   195
               Index           =   128
               Left            =   1710
               TabIndex        =   257
               Top             =   300
               Width           =   855
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   127
               Left            =   4080
               TabIndex        =   256
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "Utilization ประมาณการ"
               Height          =   195
               Index           =   126
               Left            =   6075
               TabIndex        =   255
               Top             =   690
               Width           =   1575
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่าประมาณการ"
               Height          =   195
               Index           =   125
               Left            =   1275
               TabIndex        =   254
               Top             =   690
               Width           =   1290
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Index           =   122
               Left            =   5160
               TabIndex        =   253
               Top             =   690
               Width           =   285
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               Height          =   195
               Index           =   121
               Left            =   6870
               TabIndex        =   252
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
               Index           =   120
               Left            =   8370
               TabIndex        =   251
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
               Index           =   119
               Left            =   5100
               TabIndex        =   250
               Top             =   300
               Width           =   480
            End
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   120
         TabIndex        =   85
         Top             =   6120
         Width           =   11355
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   86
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
            TabIndex        =   87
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
            TabIndex        =   88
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
            TabIndex        =   89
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
         Begin VB.Label Label57 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   93
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label56 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2700
            TabIndex        =   92
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label55 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   91
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label54 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   90
            Top             =   60
            Width           =   735
         End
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
      Begin GridEX20.GridEX GridData 
         Height          =   1800
         Left            =   120
         TabIndex        =   84
         Top             =   615
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   3175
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
         FormatStyle(1)  =   "frmEMSS295.frx":0000
         FormatStyle(2)  =   "frmEMSS295.frx":015C
         FormatStyle(3)  =   "frmEMSS295.frx":020C
         FormatStyle(4)  =   "frmEMSS295.frx":02C0
         FormatStyle(5)  =   "frmEMSS295.frx":0398
         FormatStyle(6)  =   "frmEMSS295.frx":0450
         FormatStyle(7)  =   "frmEMSS295.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS295.frx":0550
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
         TabIndex        =   94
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
         TabIndex        =   95
         Top             =   2520
         Width           =   2325
         _ExtentX        =   4101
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
         TabIndex        =   96
         TabStop         =   0   'False
         Top             =   2490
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
      Begin EMS.SmartTextBox txtTotalCostEst 
         Height          =   315
         Left            =   4800
         TabIndex        =   259
         TabStop         =   0   'False
         Top             =   2520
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00FFFFFF&
         Height          =   3260
         Index           =   0
         Left            =   120
         TabIndex        =   81
         Top             =   2880
         Width           =   11505
         Begin EMS.SmartTextBox txtRateDocNo 
            Height          =   315
            Left            =   1500
            TabIndex        =   82
            TabStop         =   0   'False
            Top             =   180
            Width           =   3140
            _ExtentX        =   5530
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
         Begin EMS.SmartTextBox txtStdTime 
            Height          =   315
            Left            =   6260
            TabIndex        =   103
            TabStop         =   0   'False
            Top             =   540
            Width           =   885
            _ExtentX        =   1561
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
         Begin EMS.SmartTextBox txtStepNo 
            Height          =   315
            Left            =   9020
            TabIndex        =   116
            TabStop         =   0   'False
            Top             =   540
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
         Begin EMS.SmartTextBox txtRateBookType 
            Height          =   315
            Left            =   6260
            TabIndex        =   117
            TabStop         =   0   'False
            Top             =   180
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
         Begin EMS.SmartTextBox txtMonthRateStep 
            Height          =   315
            Left            =   9020
            TabIndex        =   118
            TabStop         =   0   'False
            Top             =   180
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
            Caption         =   "เดือน"
            Height          =   195
            Index           =   13
            Left            =   9560
            TabIndex        =   122
            Top             =   210
            Width           =   390
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นที่"
            Height          =   195
            Index           =   9
            Left            =   8655
            TabIndex        =   121
            Top             =   570
            Width           =   315
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ช่วงขั้นอัตราค่าเช่า"
            Height          =   195
            Index           =   8
            Left            =   7730
            TabIndex        =   120
            Top             =   210
            Width           =   1275
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทค่าเช่า"
            Height          =   195
            Index           =   7
            Left            =   5240
            TabIndex        =   119
            Top             =   210
            Width           =   990
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชั่วโมงมาตรฐาน รวม"
            Height          =   195
            Index           =   2
            Left            =   4790
            TabIndex        =   105
            Top             =   570
            Width           =   1440
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ต่อปี"
            Height          =   195
            Index           =   1
            Left            =   7220
            TabIndex        =   104
            Top             =   570
            Width           =   300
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
            TabIndex        =   83
            Top             =   210
            Width           =   1335
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00FFFFFF&
         Height          =   3260
         Index           =   1
         Left            =   120
         TabIndex        =   123
         Top             =   2880
         Width           =   11505
         Begin VB.CommandButton cmdDate 
            Height          =   270
            Left            =   10395
            Style           =   1  'Graphical
            TabIndex        =   124
            TabStop         =   0   'False
            Top             =   360
            Width           =   315
         End
         Begin EMS.ComboSelect cboReportName 
            Height          =   315
            Left            =   1350
            TabIndex        =   66
            Top             =   360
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   9270
            TabIndex        =   68
            Top             =   360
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
            Left            =   5430
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   360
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
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   8865
            TabIndex        =   127
            Top             =   390
            Width           =   315
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   165
            Index           =   6
            Left            =   4740
            TabIndex        =   126
            Top             =   390
            Width           =   600
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้รายงาน"
            ForeColor       =   &H00FF0000&
            Height          =   225
            Index           =   8
            Left            =   600
            TabIndex        =   125
            Top             =   390
            Width           =   855
         End
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าซ่อมประมาณการรวมทั้งศูนย์ฯ"
         Height          =   195
         Index           =   129
         Left            =   2475
         TabIndex        =   260
         Top             =   2550
         Width           =   2235
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   2475
         TabIndex        =   99
         Top             =   240
         Width           =   990
      End
      Begin VB.Label lblorg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4380
         TabIndex        =   98
         Top             =   240
         Width           =   1260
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
         TabIndex        =   97
         Top             =   2520
         Width           =   2190
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   78
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   77
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS295"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS295"
Private Const SCREEN_ID = "EMSS295"
Private Const TITLE_NAME = "การประมาณการรายได้ค่าเช่าประจำปี"
Private mSCREEN_NO As String


Private iMode As Enum_ScrMode
Private BUDGET_EQUIP_TYPE As String
Private mlRowCount As Long
Private mColFormat As String
Private msData() As String
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mErrCode As Long


Private Enum COL_GRID
   SEQ = 0
   DOH_NO
   RENT_GROUP_CODE_DESC
   RENT_GROUP_NAME
   EQ_STATUS_NAME
   RENT_AMT_YEAR1
   RENT_AMT_YEAR2
   RENT_RATE
   EST_RENT_OCT
   EST_RENT_NOV
   EST_RENT_DEC
   EST_RENT_JAN
   EST_RENT_FAB
   EST_RENT_MAR
   EST_RENT_APR
   EST_RENT_MAY
   EST_RENT_JUN
   EST_RENT_JUL
   EST_RENT_AUG
   EST_RENT_SEP
   EST_UTILIZATION_OCT
   EST_UTILIZATION_NOV
   EST_UTILIZATION_DEC
   EST_UTILIZATION_JAN
   EST_UTILIZATION_FAB
   EST_UTILIZATION_MAR
   EST_UTILIZATION_APR
   EST_UTILIZATION_MAY
   EST_UTILIZATION_JUN
   EST_UTILIZATION_JUL
   EST_UTILIZATION_AUG
   EST_UTILIZATION_SEP
   EST_RENT_AMT
   EST_COST_AMT
   EST_UTILIZATION
   
   RENT_MONTHS_OCT
   RENT_MONTHS_NOV
   RENT_MONTHS_DEC
   RENT_MONTHS_JAN
   RENT_MONTHS_FAB
   RENT_MONTHS_MAR
   RENT_MONTHS_APR
   RENT_MONTHS_MAY
   RENT_MONTHS_JUN
   RENT_MONTHS_JUL
   RENT_MONTHS_AUG
   RENT_MONTHS_SEP
   RENT_WEEKS_OCT
   RENT_WEEKS_NOV
   RENT_WEEKS_DEC
   RENT_WEEKS_JAN
   RENT_WEEKS_FAB
   RENT_WEEKS_MAR
   RENT_WEEKS_APR
   RENT_WEEKS_MAY
   RENT_WEEKS_JUN
   RENT_WEEKS_JUL
   RENT_WEEKS_AUG
   RENT_WEEKS_SEP
   RENT_DAYS_OCT
   RENT_DAYS_NOV
   RENT_DAYS_DEC
   RENT_DAYS_JAN
   RENT_DAYS_FAB
   RENT_DAYS_MAR
   RENT_DAYS_APR
   RENT_DAYS_MAY
   RENT_DAYS_JUN
   RENT_DAYS_JUL
   RENT_DAYS_AUG
   RENT_DAYS_SEP
   RENT_HOURS_OCT
   RENT_HOURS_NOV
   RENT_HOURS_DEC
   RENT_HOURS_JAN
   RENT_HOURS_FAB
   RENT_HOURS_MAR
   RENT_HOURS_APR
   RENT_HOURS_MAY
   RENT_HOURS_JUN
   RENT_HOURS_JUL
   RENT_HOURS_AUG
   RENT_HOURS_SEP
   YEAR_MONTH_OCT
   YEAR_MONTH_NOV
   YEAR_MONTH_DEC
   YEAR_MONTH_JAN
   YEAR_MONTH_FAB
   YEAR_MONTH_MAR
   YEAR_MONTH_APR
   YEAR_MONTH_MAY
   YEAR_MONTH_JUN
   YEAR_MONTH_JUL
   YEAR_MONTH_AUG
   YEAR_MONTH_SEP
   
   DOH_ID
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   STD_TIME
   MIN_HOUR
   RATE_BOOK_TYPE
   RATE_DOC_NO
   MONTH_RATE_STEP
   STEP_NO
   RENT_TYPE_CODE
   Remark
   count
End Enum

Private Enum COL_MONTH
   SEQ = 0
   DOH_ID_M
   DOH_NO_M
   YEAR_MONTH_M
   RENT_MONTHS_M
   RENT_WEEKS_M
   RENT_DAYS_M
   RENT_HOURS_M
   EST_RENT_AMT_M
   EST_UTILIZATION_M
   COUNT_M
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

Private Sub chkFullMonth_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If chkFullMonth.Item(Index).value = Checked Then
      txtRentWeek.Item(Index).Locked = True
      txtRentDay.Item(Index).Locked = True
      txtRentHour.Item(Index).Locked = True
      txtRentWeek.Item(Index).Text = ""
      txtRentDay.Item(Index).Text = ""
      txtRentHour.Item(Index).Text = ""
   Else
      txtRentWeek.Item(Index).Locked = False
      txtRentDay.Item(Index).Locked = False
      txtRentHour.Item(Index).Locked = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkFullMonth_Click")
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
Private Function Validate_Grid(Index As Integer) As Boolean
On Error GoTo ErrHandle
   Validate_Grid = False
   
   If chkFullMonth.Item(Index).value = Unchecked And txtRentWeek.Item(Index).Text = "" And txtRentDay.Item(Index).Text = "" And txtRentDay.Item(Index).Text = "" And txtRentHour.Item(Index).Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนที่เช่า อย่างน้อย 1 รายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      GoTo BEFORE_EXIT
   End If
      
   If val(UnFormat_Number(txtRentHour.Item(Index).Text)) > val(UnFormat_Number(txtStdTime.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนที่เช่า (ชั่วโมง)", " [ต้องไม่เกินชั่วโมงมาตรฐาน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtRentHour.Item(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
      
   Validate_Grid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Grid")
   Err.Raise gErrhandler.LastErrNo, "Validate_Grid", gErrhandler.LastErrMsg
End Function
Private Function UpdateGrid(indexMonth As Integer) As Boolean
On Error GoTo ErrHandle
Dim row As Long
Dim estUti As String
Dim estAmt As String
Dim estSumUti As String
Dim i As Long
Dim totalEstAmt As Double
Dim totalEstUti As Double
Dim counthUti As Long
   row = GridData.row
   totalEstAmt = 0
   totalEstUti = 0
   If indexMonth <> 12 Then
      If Not E2_CalRentEstimate(estAmt, estUti, estSumUti, indexMonth) Then GoTo BEFORE_EXIT
      
      mArray(row, COL_GRID.RENT_MONTHS_OCT + indexMonth) = chkFullMonth.Item(indexMonth).value
      If txtRentWeek.Item(indexMonth).Text <> "" Then
         mArray(row, COL_GRID.RENT_WEEKS_OCT + indexMonth) = UnFormat_Number(txtRentWeek.Item(indexMonth).Text, 0)
      Else
         mArray(row, COL_GRID.RENT_WEEKS_OCT + indexMonth) = ""
      End If
      If txtRentDay.Item(indexMonth).Text <> "" Then
         mArray(row, COL_GRID.RENT_DAYS_OCT + indexMonth) = UnFormat_Number(txtRentDay.Item(indexMonth).Text, 0)
      Else
         mArray(row, COL_GRID.RENT_DAYS_OCT + indexMonth) = ""
      End If
      If txtRentHour.Item(indexMonth).Text <> "" Then
         mArray(row, COL_GRID.RENT_HOURS_OCT + indexMonth) = UnFormat_Number(txtRentHour.Item(indexMonth).Text, 0)
      Else
         mArray(row, COL_GRID.RENT_HOURS_OCT + indexMonth) = ""
      End If
      mArray.data(row, COL_GRID.EST_RENT_OCT + indexMonth) = Format_Number(estAmt, 2)
      mArray.data(row, COL_GRID.EST_UTILIZATION_OCT + indexMonth) = Format_Number(estUti, 2)
      
      
      counthUti = 0
      For i = 0 To 11
         totalEstAmt = totalEstAmt + UnFormat_Number(mArray(row, COL_GRID.EST_RENT_OCT + i), 2)
         If mArray(row, COL_GRID.EST_UTILIZATION_OCT + i) <> "" Then
            totalEstUti = totalEstUti + UnFormat_Number(mArray(row, COL_GRID.EST_UTILIZATION_OCT + i), 2)
            counthUti = counthUti + 1
         End If
      Next i
      If counthUti <> 0 Then
         totalEstUti = totalEstUti / counthUti
      End If

      mArray.data(row, COL_GRID.EST_RENT_AMT) = Format_Number(totalEstAmt, 2)
      mArray.data(row, COL_GRID.EST_UTILIZATION) = Format_Number(totalEstUti, 2)
   Else
      mArray(row, COL_GRID.Remark) = txtRemark.Text
      mArray(row, COL_GRID.EST_COST_AMT) = txtEstCostAmt.Text
      
   End If

   mGridEX.RefreshRowIndex (row)

   
   UpdateGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateGrid")
   Err.Raise gErrhandler.LastErrNo, "UpdateGrid", gErrhandler.LastErrMsg
End Function
Private Function E2_CalRentEstimate(estAmt As String, estUti As String, estSumUti As String, indexMonth As Integer) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim row As Long
E2_CalRentEstimate = False
   
   row = GridData.row
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "STD_TIME", UnFormat_Number(mArray(row, COL_GRID.STD_TIME), 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MIN_HOUR", UnFormat_Number(mArray(row, COL_GRID.MIN_HOUR), 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH", UnFormat_Number(mArray(row, COL_GRID.YEAR_MONTH_OCT + indexMonth), 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EST_RENT_ID", mRentEstId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mArray(row, COL_GRID.DOH_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE", mArray(row, COL_GRID.RENT_TYPE_CODE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_RATE", UnFormat_Number(mArray(row, COL_GRID.RENT_RATE))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_MONTHS", chkFullMonth.Item(indexMonth).value) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_WEEKS", UnFormat_Number(txtRentWeek.Item(indexMonth).Text, 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_DAYS", UnFormat_Number(txtRentDay.Item(indexMonth).Text, 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_HOURS", UnFormat_Number(txtRentHour.Item(indexMonth).Text, 0)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_CalRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT


   estAmt = gSASc.SASDGetValue(rcode, "EST_RENT_AMT")
   estUti = gSASc.SASDGetValue(rcode, "EST_UTILIZATION")
   estSumUti = gSASc.SASDGetValue(rcode, "SUM_EST_UTILIZATION")
   
E2_CalRentEstimate = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E2_CalRentEstimate")
   Err.Raise gErrhandler.LastErrNo, "E2_CalRentEstimate", gErrhandler.LastErrMsg
End Function

Private Sub cmdEditDetail_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index <> 12 Then
      If Not Validate_Grid(Index) Then GoTo BEFORE_EXIT
   End If
   If Not UpdateGrid(Index) Then GoTo BEFORE_EXIT
   Call SumEstGrid
   Call FocusGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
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
   Dim PathName As String
   If Not SelectFile(PathName) Then GoTo BEFORE_EXIT
   
   
   Dim mClsReport As clsPrintGrid
   Dim errcode As Long
   Dim strHeader As String
   Dim strCondition As String
   

  Load frmPreview

   Set mClsReport = New clsPrintGrid
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.InitGrid = mGridEX
   mClsReport.set_SCREEN_ID = SCREEN_ID
   
   
   mClsReport.ColumnFormat = mColFormat
   mClsReport.SET_ORIENTATION = orLandscape
   mClsReport.set_CONDITION = strCondition
   mClsReport.set_TITLE_NAME = TITLE_NAME

      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(PathName)
      Call frmPreview.mSVSP.OpenSaveFile

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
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
   
'   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
'   Me.tag = mSCREEN_NO
'   cmdAdd.tag = "ADD"
'   cmdEdit.tag = "EDIT"
'   cmdDelete.tag = "DELETE"
'   cmdPrint.tag = "PRINT"
'   cmdApprove.tag = "SEND"
'   cmdCancelAppr.tag = "CANCEL_SEND"
'   cmdSearch.tag = "SEARCH"
   
   
   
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
   Call init_VsView
   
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
'   txtRentMonth.SetFocus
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่า ปี " & IIf(bYear <> "", val(bYear) - 2, ""), 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่า ปี " & IIf(bYear <> "", val(bYear) - 1, "") & detail, 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราค่าเช่า", 2, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ ต.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ พ.ย.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ ธ.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ ม.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ ก.พ.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ มี.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ เม.ย.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ พ.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ มิ.ย.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ ก.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ ส.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการ ก.ย.", 3, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ ต.ค.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ พ.ย.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ ธ.ค.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ ม.ค.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ ก.พ.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ มี.ค.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ เม.ย.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ พ.ค.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ มิ.ย.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ ก.ค.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ ส.ค.", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION ประมาณการ ก.ย.", 4, jgexAlignRight)
      
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประมาณการทั้งปี", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าซ่อมประมาณการทั้งปี", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UTILIZATION จากการประมาณการ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "DOHID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "EST_D_ID", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 18
   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth)
   Call mArray.init(COL_GRID.count)
   Call mGridEX.InitObject(GridData, mArray, , False)
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
   mColFormat = ""
   For m_ColCount = 1 To GridData.Columns.count
      mColFormat = mColFormat & GridData.Columns(m_ColCount).Width
      If m_ColCount <> GridData.Columns.count Then mColFormat = mColFormat & "|"
   Next m_ColCount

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
Dim rowCountM As Long
Dim pData() As String
Dim pDataMonth() As String
Dim BudgetYear As String
Dim pCode As String
Dim cls As clsPipeData
Dim clsMonth As clsPipeData
Dim strTEMP As String
Dim i As Long
Dim i_month As Long
Dim totalRentEst As Double
Dim totalCostEst As Double
Dim monthArray As CgrdArray

   Set monthArray = New CgrdArray
   monthArray.init (COL_MONTH.COUNT_M)
   
   
   mArray.Clear
   monthArray.Clear
   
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

 If Not CallService(gSASc, "E2_GetRentEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
 
 pCode = SASDGetValue(gSASc, rcode, "RET_CODE")
 If pCode = CStr(RET_DATA_NOT_FOUND) Then
   pMsgDetail = " การประมาณการรายได้ค่าเช่า ปีงบประมาณ " & txtBudgetYear.Text & " ต้องการจัดทำบัญชีหรือไม่"
 Else
   pMsgDetail = ""
 End If
 errcode = pCode
   
   
  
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
   rowCountM = val(SASDGetValue(gSASc, rcode, "ROW_COUNT_M"))
   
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
   
   ReDim pData(COL_GRID.count - 1) As String
   ReDim pDataMonth(COL_MONTH.COUNT_M - 1) As String
   
   Set cls = New clsPipeData
   Set clsMonth = New clsPipeData


   If Not cls.init(gSASc, ColumnPipe, rowCount, COL_GRID.count, rcode) Then GoTo BEFORE_EXIT
   If Not clsMonth.init(gSASc, ColumnPipe, rowCountM, COL_MONTH.COUNT_M, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL_GRID.DOH_ID, "DOH_ID")
   Call cls.SetValue(COL_GRID.DOH_NO, "DOH_NO")
   Call cls.SetValue(COL_GRID.EQ_STATUS_NAME, "EQ_STATUS_NAME")
   Call cls.SetValue(COL_GRID.EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL_GRID.RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL_GRID.RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(COL_GRID.RENT_AMT_YEAR1, "RENT_AMT_YEAR1")
   Call cls.SetValue(COL_GRID.RENT_AMT_YEAR2, "RENT_AMT_YEAR2")
   Call cls.SetValue(COL_GRID.RENT_RATE, "RENT_RATE")
   Call cls.SetValue(COL_GRID.RATE_BOOK_TYPE, "RATE_BOOK_TYPE")
   Call cls.SetValue(COL_GRID.STD_TIME, "STD_TIME")
   Call cls.SetValue(COL_GRID.MIN_HOUR, "MIN_HOUR")
   Call cls.SetValue(COL_GRID.RATE_DOC_NO, "RATE_DOC_NO")
   Call cls.SetValue(COL_GRID.MONTH_RATE_STEP, "MONTH_RATE_STEP")
   Call cls.SetValue(COL_GRID.STEP_NO, "STEP_NO")
   Call cls.SetValue(COL_GRID.RENT_TYPE_CODE, "RENT_TYPE_CODE")
   Call cls.SetValue(COL_GRID.EST_RENT_AMT, "EST_RENT_AMT")
   Call cls.SetValue(COL_GRID.EST_COST_AMT, "EST_COST_AMT")
   Call cls.SetValue(COL_GRID.EST_UTILIZATION, "EST_UTILIZATION")
   Call cls.SetValue(COL_GRID.Remark, "REMARK")


   Call clsMonth.SetValue(COL_MONTH.DOH_ID_M, "DOH_ID_M")
   Call clsMonth.SetValue(COL_MONTH.DOH_NO_M, "DOH_NO_M")
   Call clsMonth.SetValue(COL_MONTH.YEAR_MONTH_M, "YEAR_MONTH_M")
   Call clsMonth.SetValue(COL_MONTH.RENT_MONTHS_M, "RENT_MONTHS_M")
   Call clsMonth.SetValue(COL_MONTH.RENT_WEEKS_M, "RENT_WEEKS_M")
   Call clsMonth.SetValue(COL_MONTH.RENT_DAYS_M, "RENT_DAYS_M")
   Call clsMonth.SetValue(COL_MONTH.RENT_HOURS_M, "RENT_HOURS_M")
   Call clsMonth.SetValue(COL_MONTH.EST_RENT_AMT_M, "EST_RENT_AMT_M")
   Call clsMonth.SetValue(COL_MONTH.EST_UTILIZATION_M, "EST_UTILIZATION_M")
      
   For i = 0 To rowCountM - 1
      Dim tmpstr As String
      ReDim pDataMonth(COL_MONTH.COUNT_M - 1) As String
      pDataMonth(COL_MONTH.SEQ) = i + 1
      pDataMonth(COL_MONTH.DOH_ID_M) = clsMonth.GetValue(COL_MONTH.DOH_ID_M)
      pDataMonth(COL_MONTH.DOH_NO_M) = clsMonth.GetValue(COL_MONTH.DOH_NO_M)
      pDataMonth(COL_MONTH.YEAR_MONTH_M) = clsMonth.GetValue(COL_MONTH.YEAR_MONTH_M)
      pDataMonth(COL_MONTH.RENT_MONTHS_M) = clsMonth.GetValue(COL_MONTH.RENT_MONTHS_M)
      pDataMonth(COL_MONTH.RENT_WEEKS_M) = clsMonth.GetValue(COL_MONTH.RENT_WEEKS_M)
      pDataMonth(COL_MONTH.RENT_DAYS_M) = clsMonth.GetValue(COL_MONTH.RENT_DAYS_M)
      pDataMonth(COL_MONTH.RENT_HOURS_M) = clsMonth.GetValue(COL_MONTH.RENT_HOURS_M)
      tmpstr = clsMonth.GetValue(COL_MONTH.EST_RENT_AMT_M)
      If tmpstr <> "" Then
         pDataMonth(COL_MONTH.EST_RENT_AMT_M) = Format_Number(tmpstr)
      Else
         pDataMonth(COL_MONTH.EST_RENT_AMT_M) = ""
      End If
      
      tmpstr = clsMonth.GetValue(COL_MONTH.EST_UTILIZATION_M)
      If tmpstr <> "" Then
         pDataMonth(COL_MONTH.EST_UTILIZATION_M) = Format_Number(tmpstr)
      Else
         pDataMonth(COL_MONTH.EST_UTILIZATION_M) = ""
      End If
      monthArray.Add pDataMonth
   Next
   
   For i = 0 To rowCount - 1
      Dim tmpstr1 As String
      ReDim pData(COL_GRID.count - 1) As String
      pData(COL_GRID.SEQ) = i + 1
      pData(COL_GRID.DOH_ID) = cls.GetValue(COL_GRID.DOH_ID)
      pData(COL_GRID.DOH_NO) = Format_Machine(cls.GetValue(COL_GRID.DOH_NO))
      pData(COL_GRID.EQ_TYPE_CODE) = cls.GetValue(COL_GRID.EQ_TYPE_CODE)
      pData(COL_GRID.RENT_GROUP_CODE) = cls.GetValue(COL_GRID.RENT_GROUP_CODE)
      pData(COL_GRID.RENT_GROUP_NAME) = cls.GetValue(COL_GRID.RENT_GROUP_NAME)
      pData(COL_GRID.STD_TIME) = cls.GetValue(COL_GRID.STD_TIME)
      pData(COL_GRID.MIN_HOUR) = cls.GetValue(COL_GRID.MIN_HOUR)
      pData(COL_GRID.EQ_STATUS_NAME) = cls.GetValue(COL_GRID.EQ_STATUS_NAME)
      pData(COL_GRID.RENT_AMT_YEAR1) = Format_Number(cls.GetValue(COL_GRID.RENT_AMT_YEAR1))
      pData(COL_GRID.RENT_AMT_YEAR2) = Format_Number(cls.GetValue(COL_GRID.RENT_AMT_YEAR2))
      pData(COL_GRID.RENT_RATE) = Format_Number(cls.GetValue(COL_GRID.RENT_RATE))
      pData(COL_GRID.RATE_BOOK_TYPE) = cls.GetValue(COL_GRID.RATE_BOOK_TYPE)
      pData(COL_GRID.RATE_DOC_NO) = cls.GetValue(COL_GRID.RATE_DOC_NO)
      pData(COL_GRID.MONTH_RATE_STEP) = cls.GetValue(COL_GRID.MONTH_RATE_STEP)
      pData(COL_GRID.STEP_NO) = cls.GetValue(COL_GRID.STEP_NO)
      pData(COL_GRID.RENT_TYPE_CODE) = cls.GetValue(COL_GRID.RENT_TYPE_CODE)
      tmpstr1 = cls.GetValue(COL_GRID.EST_RENT_AMT)
      If tmpstr1 <> "" Then
         pData(COL_GRID.EST_RENT_AMT) = Format_Number(tmpstr1)
      Else
         pData(COL_GRID.EST_RENT_AMT) = ""
      End If
      tmpstr1 = cls.GetValue(COL_GRID.EST_COST_AMT)
      If tmpstr1 <> "" Then
         pData(COL_GRID.EST_COST_AMT) = Format_Number(tmpstr1)
      Else
         pData(COL_GRID.EST_COST_AMT) = ""
      End If
      tmpstr1 = cls.GetValue(COL_GRID.EST_UTILIZATION)
      If tmpstr1 <> "" Then
         pData(COL_GRID.EST_UTILIZATION) = Format_Number(tmpstr1, , False)
      Else
         pData(COL_GRID.EST_UTILIZATION) = ""
      End If
      pData(COL_GRID.Remark) = cls.GetValue(COL_GRID.Remark)

      pData(COL_GRID.RENT_GROUP_CODE_DESC) = pData(COL_GRID.EQ_TYPE_CODE) & "-" & pData(COL_GRID.RENT_GROUP_CODE)
'      pData(COL_GRID.EST_RENT_AMT) = IIf(pData(COL_GRID.EST_RENT_AMT) <> "", Format_Number(pData(COL_GRID.EST_RENT_AMT)), "")
      
      For i_month = 0 To monthArray.ItemCount
         If Replace(pData(COL_GRID.DOH_NO), "-", "") = monthArray.data(i_month, COL_MONTH.DOH_NO_M) And _
            pData(COL_GRID.DOH_ID) = monthArray.data(i_month, COL_MONTH.DOH_ID_M) Then
            Dim strMonth As String
            strMonth = ""
            strMonth = Mid(monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M), 5, 2)
            Select Case strMonth
            Case "01"
               pData(COL_GRID.EST_RENT_JAN) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_JAN) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_JAN) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_JAN) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_JAN) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_JAN) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_JAN) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "02"
               pData(COL_GRID.EST_RENT_FAB) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_FAB) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_FAB) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_FAB) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_FAB) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_FAB) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_FAB) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "03"
               pData(COL_GRID.EST_RENT_MAR) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_MAR) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_MAR) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_MAR) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_MAR) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_MAR) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_MAR) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "04"
               pData(COL_GRID.EST_RENT_APR) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_APR) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_APR) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_APR) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_APR) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_APR) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_APR) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "05"
               pData(COL_GRID.EST_RENT_MAY) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_MAY) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_MAY) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_MAY) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_MAY) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_MAY) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_MAY) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "06"
               pData(COL_GRID.EST_RENT_JUN) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_JUN) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_JUN) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_JUN) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_JUN) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_JUN) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_JUN) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "07"
               pData(COL_GRID.EST_RENT_JUL) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_JUL) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_JUL) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_JUL) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_JUL) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_JUL) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_JUL) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "08"
               pData(COL_GRID.EST_RENT_AUG) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_AUG) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_AUG) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_AUG) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_AUG) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_AUG) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_AUG) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "09"
               pData(COL_GRID.EST_RENT_SEP) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_SEP) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_SEP) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_SEP) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_SEP) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_SEP) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_SEP) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "10"
               pData(COL_GRID.EST_RENT_OCT) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_OCT) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_OCT) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_OCT) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_OCT) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_OCT) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_OCT) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "11"
               pData(COL_GRID.EST_RENT_NOV) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_NOV) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_NOV) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_NOV) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_NOV) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_NOV) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_NOV) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case "12"
               pData(COL_GRID.EST_RENT_DEC) = monthArray.data(i_month, COL_MONTH.EST_RENT_AMT_M)
               pData(COL_GRID.EST_UTILIZATION_DEC) = monthArray.data(i_month, COL_MONTH.EST_UTILIZATION_M)
               pData(COL_GRID.RENT_MONTHS_DEC) = monthArray.data(i_month, COL_MONTH.RENT_MONTHS_M)
               pData(COL_GRID.RENT_WEEKS_DEC) = monthArray.data(i_month, COL_MONTH.RENT_WEEKS_M)
               pData(COL_GRID.RENT_DAYS_DEC) = monthArray.data(i_month, COL_MONTH.RENT_DAYS_M)
               pData(COL_GRID.RENT_HOURS_DEC) = monthArray.data(i_month, COL_MONTH.RENT_HOURS_M)
               pData(COL_GRID.YEAR_MONTH_DEC) = monthArray.data(i_month, COL_MONTH.YEAR_MONTH_M)
            Case Else
            End Select
         End If
      Next i_month
      totalRentEst = totalRentEst + UnFormat_Number(pData(COL_GRID.EST_RENT_AMT))
      totalCostEst = totalCostEst + UnFormat_Number(pData(COL_GRID.EST_COST_AMT))
      
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   
   txtTotalRentEst.Text = Format_Number(totalRentEst)
   txtTotalCostEst.Text = Format_Number(totalCostEst)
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
      If (TypeOf obj Is CheckBox) Then
         obj.value = Unchecked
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
   cmdAdd.Visible = False
   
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
   
'   txtRentDay.Locked = Not value
'   txtRentHour.Locked = Not value
'   txtRentMonth.Locked = Not value
'   txtRentWeek.Locked = Not value
'   txtRemark.Locked = Not value
'   cmdDetailEdit.Enabled = value
   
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
               obj.Enabled = True
            End If
            If TypeOf obj Is CommandButton And obj.Name = cmdEditDetail.Item(0).Name Then
               obj.Enabled = False
            End If
            If TypeOf obj Is CheckBox Then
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
            If TypeOf obj Is CommandButton And obj.Name = cmdEditDetail.Item(0).Name Then
               obj.Enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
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
            If TypeOf obj Is CommandButton And obj.Name = cmdEditDetail.Item(0).Name Then
               obj.Enabled = True
            End If
            If TypeOf obj Is CheckBox Then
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
         Dim i As Integer
         For i = 0 To 11
            If chkFullMonth.Item(i).value = Checked Then
               txtRentWeek.Item(i).Locked = True
               txtRentDay.Item(i).Locked = True
               txtRentHour.Item(i).Locked = True
            Else
               txtRentWeek.Item(i).Locked = False
               txtRentDay.Item(i).Locked = False
               txtRentHour.Item(i).Locked = False
            End If
         Next i
         Call EnableControl(True)
      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
             If TypeOf obj Is CommandButton And obj.Name = cmdEditDetail.Item(0).Name Then
               obj.Enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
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
Dim mROWS As Long
Dim i As Long
Dim j As Long
Dim sYear As String
Dim rentAmt As String
Dim Remark As String
Dim reportName As String
Dim reportPos As String
Dim reportDate As String
Dim DOHNO As String
Dim DOHID As String
Dim p_est_cost_amt As String
Dim rentEstId As String

Input_InsVarData = False

   sROWS = 0
   mROWS = 0
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 1 To mArray.ItemCount
      
      DOHID = mArray(i, COL_GRID.DOH_ID)
      Remark = mArray(i, COL_GRID.Remark)
      If mArray(i, COL_GRID.EST_COST_AMT) <> "" Then
         p_est_cost_amt = UnFormat_Number(mArray(i, COL_GRID.EST_COST_AMT), 2)
      Else
         p_est_cost_amt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", DOHID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", Remark, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EST_COST_AMT", p_est_cost_amt, sROWS) Then GoTo BEFORE_EXIT
      
      For j = 0 To 11
         If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID_M", mArray(i, COL_GRID.DOH_ID), mROWS) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "YEAR_MONTH_M", mArray(i, COL_GRID.YEAR_MONTH_OCT + j), mROWS) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "RENT_MONTHS_M", mArray(i, COL_GRID.RENT_MONTHS_OCT + j), mROWS) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "RENT_WEEKS_M", mArray(i, COL_GRID.RENT_WEEKS_OCT + j), mROWS) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "RENT_DAYS_M", mArray(i, COL_GRID.RENT_DAYS_OCT + j), mROWS) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "RENT_HOURS_M", mArray(i, COL_GRID.RENT_HOURS_OCT + j), mROWS) Then GoTo BEFORE_EXIT
         If mArray(i, COL_GRID.EST_RENT_OCT + j) <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "EST_RENT_AMT_M", UnFormat_Number(mArray(i, COL_GRID.EST_RENT_OCT + j)), mROWS) Then GoTo BEFORE_EXIT
         Else
            If Not SASDAddVar_Array(gSASc, pSASD, "EST_RENT_AMT_M", "", mROWS) Then GoTo BEFORE_EXIT
         End If
         If mArray(i, COL_GRID.EST_UTILIZATION_OCT + j) <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "EST_UTILIZATION_M", UnFormat_Number(mArray(i, COL_GRID.EST_UTILIZATION_OCT + j), 2), mROWS) Then GoTo BEFORE_EXIT
         Else
            If Not SASDAddVar_Array(gSASc, pSASD, "EST_UTILIZATION_M", "", mROWS) Then GoTo BEFORE_EXIT
         End If
         mROWS = mROWS + 1
      Next j
      sROWS = sROWS + 1
   Next i

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", sROWS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT_M", mROWS) Then GoTo BEFORE_EXIT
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
   
'   If mArray(GridData.row, col.RENT_DESC) = "" Then
''      cmdDetailEdit.Enabled = False
'      GoTo BEFORE_EXIT
'   Else
''      cmdDetailEdit.Enabled = True
'   End If
   
   
   mLock.UnlockUI
'   txtRentMonth.SetFocus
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
      Call ClearFieldNonHeader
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
   
   For i = 0 To 1
      fraTab(i).Visible = False
      fraTab(i).BackColor = COLOR_TAB_PANEL
'      fraTab(i).top = 4290
'      fraTab(i).Width = 11505
'      fraTab(i).Left = 120
'      fraTab(i).Height = 1755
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
   For i = 0 To 1
      If Index <> i Then
         fraTab(i).Visible = False
      End If
   Next
   If Index = 1 Then
      VSViewPort1.Visible = False
   Else
      VSViewPort1.Visible = True
   End If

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
Dim i As Long
   row = GridData.row
   If mArray.ItemCount <= 0 Or row < 1 Then GoTo BEFORE_EXIT
'   If mArray(row, COL_GRID.RENT_DESC) = "" Then
''      cmdDetailEdit.Enabled = False
'   Else
''      cmdDetailEdit.Enabled = True And iMode = edit
'   End If
   txtRateDocNo.Text = mArray(row, COL_GRID.RATE_DOC_NO)
   txtRateBookType.Text = GetEquipRentTypeName(mArray(row, COL_GRID.RENT_TYPE_CODE))
   txtMonthRateStep.Text = mArray(row, COL_GRID.MONTH_RATE_STEP)
   txtStepNo.Text = mArray(row, COL_GRID.STEP_NO)
   txtRemark.Text = mArray(row, COL_GRID.Remark)
   txtEstCostAmt.Text = mArray(row, COL_GRID.EST_COST_AMT)
   txtStdTime.Text = mArray(row, COL_GRID.STD_TIME)
   For i = 0 To 11
      chkFullMonth.Item(i).value = IIf(mArray(row, COL_GRID.RENT_MONTHS_OCT + i) <> "", mArray(row, COL_GRID.RENT_MONTHS_OCT + i), Unchecked)
      txtRentWeek.Item(i).Text = mArray(row, COL_GRID.RENT_WEEKS_OCT + i)
      txtRentDay.Item(i).Text = mArray(row, COL_GRID.RENT_DAYS_OCT + i)
      txtRentHour.Item(i).Text = mArray(row, COL_GRID.RENT_HOURS_OCT + i)
      txtEstRentAmtM.Item(i).Text = mArray(row, COL_GRID.EST_RENT_OCT + i)
      txtEstUtiliZaTionM.Item(i).Text = mArray(row, COL_GRID.EST_UTILIZATION_OCT + i)
      
      If iMode = edit Then
         If chkFullMonth.Item(i).value = Checked Then
            txtRentWeek.Item(i).Locked = True
            txtRentDay.Item(i).Locked = True
            txtRentHour.Item(i).Locked = True
         Else
            txtRentWeek.Item(i).Locked = False
            txtRentDay.Item(i).Locked = False
            txtRentHour.Item(i).Locked = False
         End If
      End If
      
   Next i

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
Dim totalEstCost As Double
   totalEstRent = 0
   totalEstCost = 0
   For i = 1 To mArray.ItemCount
      totalEstRent = totalEstRent + UnFormat_Number(mArray(i, COL_GRID.EST_RENT_AMT))
      totalEstCost = totalEstCost + UnFormat_Number(mArray(i, COL_GRID.EST_COST_AMT))
   Next i
   
   txtTotalRentEst.Text = Format_Number(totalEstRent)
   txtTotalCostEst.Text = Format_Number(totalEstCost)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumEstGrid")
   Err.Raise gErrhandler.LastErrNo, "SumEstGrid", gErrhandler.LastErrMsg
End Sub

Private Sub init_VsView()
On Error GoTo ErrHandle
Dim i As Long
Dim top As Single
   top = top + fraTab(14).Height
For i = 2 To fraTab.count - 2
   fraTab(i).top = top
   top = top + fraTab(i).Height
Next
VSViewPort1.VirtualHeight = top

'+ fraTab(2).Height

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_VsView")
   Err.Raise gErrhandler.LastErrNo, "init_VsView", gErrhandler.LastErrMsg
End Sub

Private Function SelectFile(PathName As String) As Boolean
On Error GoTo ErrHandle
   SelectFile = False
   ExportFromCsv.FileName = "EMSS295"
   ExportFromCsv.CancelError = True
   ExportFromCsv.DialogTitle = "ระบุชื่อ File"
   ExportFromCsv.InitDir = gAppPathReport
   ExportFromCsv.DefaultExt = "csv"
   ExportFromCsv.Flags = cdlOFNOverwritePrompt
   ExportFromCsv.Filter = "CSV (*.csv)|*.csv"
   ExportFromCsv.FilterIndex = 1
   ExportFromCsv.ShowSave
   
   On Error GoTo ErrHandle
   
   PathName = ExportFromCsv.FileName
      
   If Not ValidateFileName(Trim$(PathName)) Then
      GoTo BEFORE_EXIT
   End If
   
   SelectFile = True

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFIle")
   Err.Raise gErrhandler.LastErrNo, "SelectFIle", gErrhandler.LastErrMsg
End Function


