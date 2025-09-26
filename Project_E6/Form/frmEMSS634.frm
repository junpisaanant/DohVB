VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS634 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9615
   ClientLeft      =   -210
   ClientTop       =   1800
   ClientWidth     =   12495
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   9615
   ScaleWidth      =   12495
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdImport 
      Caption         =   "นำเข้า File"
      Height          =   375
      Left            =   4950
      TabIndex        =   22
      Top             =   6620
      Width           =   945
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   3960
      TabIndex        =   21
      Top             =   6620
      Width           =   945
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   17
      Top             =   6620
      Width           =   945
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1020
      TabIndex        =   18
      Top             =   6620
      Width           =   945
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2010
      TabIndex        =   19
      Top             =   6620
      Width           =   945
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2985
      TabIndex        =   20
      Top             =   6620
      Width           =   945
   End
   Begin VB.Frame frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6520
      Left            =   0
      TabIndex        =   29
      Top             =   0
      Width           =   11655
      Begin VB.CheckBox chkFuel 
         BackColor       =   &H80000009&
         Caption         =   "น้ำมันเชื้อเพลิง"
         Height          =   255
         Left            =   9350
         TabIndex        =   48
         Top             =   2080
         Visible         =   0   'False
         Width           =   1500
      End
      Begin VB.CommandButton cmdCannt 
         Caption         =   "แก้ไขสถานะ"
         Height          =   375
         Left            =   9780
         TabIndex        =   16
         Top             =   5400
         Width           =   1575
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmEMSS634.frx":0000
         Left            =   3240
         List            =   "frmEMSS634.frx":0002
         TabIndex        =   15
         Text            =   "Combo1"
         Top             =   3990
         Width           =   2025
      End
      Begin VB.CommandButton cmdView3 
         Caption         =   "..."
         Height          =   315
         Left            =   3830
         TabIndex        =   10
         Top             =   2430
         Width           =   365
      End
      Begin VB.CommandButton cmdView4 
         Caption         =   "..."
         Height          =   315
         Left            =   3810
         TabIndex        =   1
         Top             =   877
         Width           =   365
      End
      Begin VB.CommandButton cmdView2 
         Caption         =   "..."
         Height          =   315
         Left            =   3830
         TabIndex        =   7
         Top             =   2040
         Width           =   365
      End
      Begin VB.CommandButton cmdView1 
         Caption         =   "..."
         Height          =   315
         Left            =   5160
         TabIndex        =   4
         Top             =   1260
         Width           =   365
      End
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9645
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   6000
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin EMS.SmartTextBox txtUserModify 
         Height          =   315
         Left            =   6345
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   6000
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin EMS.SmartTextBox txtDateCreate 
         Height          =   315
         Left            =   3705
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   6000
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin EMS.SmartTextBox txtUserCreate 
         Height          =   315
         Left            =   645
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   6000
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin EMS.SmartTextBox txtPSize 
         Height          =   315
         Left            =   3240
         TabIndex        =   12
         Top             =   2820
         Width           =   5940
         _ExtentX        =   10478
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   3240
         TabIndex        =   5
         Top             =   1650
         Width           =   5940
         _ExtentX        =   10478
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
      Begin EMS.SmartTextBox txtPartCode 
         Height          =   315
         Left            =   3240
         TabIndex        =   3
         Top             =   1260
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtPTypeCode 
         Height          =   315
         Left            =   3240
         TabIndex        =   6
         Top             =   2040
         Width           =   555
         _ExtentX        =   979
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   3240
         TabIndex        =   0
         Top             =   870
         Width           =   555
         _ExtentX        =   979
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   4200
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   870
         Width           =   5025
         _ExtentX        =   8864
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
      Begin EMS.SmartTextBox txtPTypeName 
         Height          =   315
         Left            =   4200
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   2040
         Width           =   4980
         _ExtentX        =   8784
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
      Begin EMS.SmartTextBox txtUnitCode 
         Height          =   315
         Left            =   3240
         TabIndex        =   9
         Top             =   2430
         Width           =   555
         _ExtentX        =   979
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtUnitName 
         Height          =   315
         Left            =   4200
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   2430
         Width           =   4980
         _ExtentX        =   8784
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
      Begin EMS.SmartTextBox txtPModel 
         Height          =   315
         Left            =   3240
         TabIndex        =   13
         Top             =   3210
         Width           =   5940
         _ExtentX        =   10478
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   3240
         TabIndex        =   14
         Top             =   3600
         Width           =   7485
         _ExtentX        =   13203
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
      Begin EMS.SmartTextBox txtPetrolGradeCode 
         Height          =   315
         Left            =   6690
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   1260
         Width           =   1890
         _ExtentX        =   3334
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
      Begin EMS.SmartTextBox txtPetrolGradeOrder 
         Height          =   315
         Left            =   9225
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   1260
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Label lblPetrolGradeOrder 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ลำดับที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8655
         TabIndex        =   52
         Top             =   1320
         Width           =   480
      End
      Begin VB.Label lblPetrolGradeCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสชนิดน้ำมัน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5595
         TabIndex        =   50
         Top             =   1320
         Width           =   1035
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   195
         Index           =   6
         Left            =   2985
         TabIndex        =   47
         Top             =   3270
         Width           =   210
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   2685
         TabIndex        =   46
         Top             =   1695
         Width           =   510
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   8
         Left            =   2730
         TabIndex        =   45
         Top             =   4050
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสหน่วยนับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   2265
         TabIndex        =   44
         Top             =   2490
         Width           =   930
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   5
         Left            =   2610
         TabIndex        =   43
         Top             =   930
         Width           =   585
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทพัสดุ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   2040
         TabIndex        =   42
         Top             =   2100
         Width           =   1155
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   2235
         TabIndex        =   41
         Top             =   1320
         Width           =   960
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาดพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   2490
         TabIndex        =   40
         Top             =   2880
         Width           =   705
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Index           =   7
         Left            =   2520
         TabIndex        =   39
         Top             =   3660
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Index           =   11
         Left            =   5595
         TabIndex        =   38
         Top             =   6060
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Index           =   12
         Left            =   8700
         TabIndex        =   37
         Top             =   6060
         Width           =   885
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   10
         Left            =   3000
         TabIndex        =   36
         Top             =   6060
         Width           =   645
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   35
         Top             =   6060
         Width           =   435
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   525
      Left            =   5985
      TabIndex        =   33
      Top             =   6560
      Width           =   4065
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   24
         Top             =   150
         Width           =   2385
         _ExtentX        =   4207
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
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   23
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   3600
         TabIndex        =   25
         Top             =   150
         Width           =   365
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10575
      TabIndex        =   27
      Top             =   6620
      Width           =   1000
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10575
      TabIndex        =   28
      Top             =   6620
      Width           =   1000
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9525
      TabIndex        =   26
      Top             =   6620
      Width           =   1000
   End
End
Attribute VB_Name = "frmEMSS634"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mSCREEN_NO As String
Private Const OBJ_CODE = "EDIT_STATUS"
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS634"
Private Const FORM_TITLE = "ข้อมูลรหัสพัสดุ"
Private Const SCREEN_ID = "EMSS634"

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Private on_first_load As Boolean

Private m_colClsPart As Collection
Private m_colClsPartOld As Collection

Private m_strMakeCode As String
Private m_strMakeName As String
Private m_strPartTypeID As String
Private m_strPartModel As String
Private m_strPartTypeCode As String
Private m_strUnitID As String
Private m_strUnitCode As String
Private m_strMakeID As String
Private m_strPartID As String

Private m_FlagFuel As String

Private m_strMakeCode_Old As String
Private m_strMakeName_Old As String
Private m_strPartTypeID_Old As String
Private m_strPartModel_Old As String
Private m_strPartTypeCode_Old As String
Private m_strUnitID_Old As String
Private m_strUnitCode_Old As String
Private m_strMakeID_Old As String
Private m_strPartID_Old As String

Private txtMakeCode_Old As String
Private txtMakeName_Old As String
Private txtPartCode_Old As String
Private txtPartName_Old As String
Private txtPTypeCode_Old As String
Private txtPTypeName_Old As String
Private txtUnitCode_Old As String
Private txtUnitName_Old As String
Private txtPSize_Old As String
Private txtPModel_Old As String
Private txtRemark_Old As String
Private chkStatus_Old As Long
Private cboStatus_old As String

Private sPartCodeOld As String
Private strPartCodeOld As String
Private sMakeCodeOld As String
Private sMakeNameOld As String
Private sPartIDOld As String
Private sMakeIDOld As String
Private sLastSelCursor As String

Private mMAKE_CODE As String
Private mMAKE_NAME As String
Private mPART_CODE As String
Private mPART_NAME As String

Private mOld_make_no As String
Private mOld_part_no As String
Private HAS_PERMI As Boolean
Private aPermission() As Type_Permission
Private Const CONST_FILE_COL_COUNT = 9
Private Const CONST_ORDER_NO = 0
Private Const CONST_MAKE_CODE = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_PART_TYPE_CODE = 4
Private Const CONST_PART_UNIT_CODE = 5
Private Const CONST_PART_SIZE = 6
Private Const CONST_PART_MODEL = 7
Private Const CONST_REMARK = 8


'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################

Public Property Let Mode(pData As Enum_ScrMode)
   iMode = pData
End Property

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkToFile.value = checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCannt_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iModeOld = iMode
   iMode = Initial
   Call ClearField
   Call ClearData
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

   frmEMSS644.Show vbModal
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCannt_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS634s


   Set frm = New frmEMSS634s
   
   frm.Show vbModal

   If Not frm.isConFirm Then GoTo BEFORE_EXIT:
   If Not importFile(frm.filename) Then GoTo BEFORE_EXIT:

   
BEFORE_EXIT:

   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function importFile(filename As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim lngOutCode As Long
   Dim FileData As TextStream
   Dim arrData As Collection
   Dim pData() As String
   Dim value As String
   Dim sCode As String, sName As String, sPTypeCode As String
   Dim sUnitCode As String, sPSize As String, sMakeCode As String, sPModel As String
   Dim sMark As String, sSTATUS As String, sOrderNo As String
   Dim sData As String
   Dim cls As clsImportFile
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim frm As frmEMSS645

   i = 0
   Set frm = New frmEMSS645
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   Set cls = New clsImportFile
   
   If Not cls.OpenFile(filename, FileData, CONST_FILE_COL_COUNT) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT
   Set arrData = cls.data
   For j = 0 To arrData.count - 1
      ReDim pData(CONST_FILE_COL_COUNT) As String
      pData = arrData(j + 1)
      sData = ""
      For k = 0 To CONST_FILE_COL_COUNT
         sData = sData & pData(k)
         If sData <> "" Then Exit For
      Next k
      
      If sData = "" Then GoTo NEXT_LOOP
      
    '  If Not ValidateImport(pData, j + 1) Then GoTo BEFORE_EXIT
      sOrderNo = pData(CONST_ORDER_NO)
      sCode = pData(CONST_PART_CODE)
      sName = pData(CONST_PART_NAME)
      sPTypeCode = pData(CONST_PART_TYPE_CODE)
      sUnitCode = pData(CONST_PART_UNIT_CODE)
      sPSize = pData(CONST_PART_SIZE)
      sMakeCode = pData(CONST_MAKE_CODE)
      sPModel = pData(CONST_PART_MODEL)
      sMark = pData(CONST_REMARK)
      sSTATUS = "Y"

      If Not SASDAddVar_Array(gSASc, pSASD, "ORDER_NO", sOrderNo, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_CODE", sCode, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_NAME", sName, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_TYPE_CODE", sPTypeCode, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_CODE", sUnitCode, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_SIZE", sPSize, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MAKE_CODE", sMakeCode, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PART_MODEL", sPModel, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", sMark, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "STATUS", sSTATUS, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_FUEL", "N", i) Then GoTo BEFORE_EXIT
   i = i + 1
NEXT_LOOP:
   Next j
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", i) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_ImpPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If gSASc.SASDGetValue(lngOutCode, "ROW_COUNT") <> "" Then
      frm.R_CODE = lngOutCode
      Load frm
      frm.Show vbModal
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtMAKECODE.Text = sMakeCode
   Call GetMake
   txtPARTCODE.Text = sCode
   Call GetData
   Call LoadAll
   iMode = Ready
   strPartCodeOld = txtPARTCODE.Text
   sPartCodeOld = txtPARTCODE.Text
   sMakeCodeOld = txtMAKECODE.Text
   sMakeNameOld = txtMAKENAME.Text
   sPartIDOld = m_strPartID
   sMakeIDOld = m_strMakeID
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   

   importFile = True
   
   
BEFORE_EXIT:
   Unload frm
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "importFile")
   Err.Raise gErrhandler.LastErrNo, "importFile", gErrhandler.LastErrMsg
End Function

Private Function ValidateImport(pData() As String, row As Long) As Boolean
On Error GoTo ErrHandle
ValidateImport = False
Dim str As String

   str = " บรรทัดที่" & row + 1 & " "
   
   
   If pData(CONST_MAKE_CODE) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รหัสยี่ห้อ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(CONST_MAKE_CODE)) <> 4 Then
      Call MsgBox(GetMsg(Invalid_Data, "รหัสยี่ห้อ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(CONST_MAKE_CODE)) Then
      Call MsgBox(GetMsg(Invalid_Data, "รหัสยี่ห้อ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   

   If pData(CONST_PART_CODE) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รหัสยี่ห้อ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(CONST_PART_CODE)) > 20 Then
      Call MsgBox(GetMsg(Invalid_Data, "รหัสยี่ห้อ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(CONST_PART_NAME) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "ชื่อพัสดุ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(CONST_PART_NAME)) > 50 Then
      Call MsgBox(GetMsg(Invalid_Data, "ชื่อพัสดุ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
         
         
   If pData(CONST_PART_TYPE_CODE) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รหัสประเภทพัสดุ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(CONST_PART_TYPE_CODE)) <> 2 Then
      Call MsgBox(GetMsg(Invalid_Data, "รหัสประเภทพัสดุ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(CONST_PART_TYPE_CODE)) Then
      Call MsgBox(GetMsg(Invalid_Data, "รหัสประเภทพัสดุ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

            
   If pData(CONST_PART_UNIT_CODE) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รหัสหน่วยนับ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(CONST_PART_UNIT_CODE)) > 3 Then
      Call MsgBox(GetMsg(Invalid_Data, "รหัสหน่วยนับ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   
   
   If Len(pData(CONST_PART_SIZE)) > 50 Then
      Call MsgBox(GetMsg(Invalid_Data, "ขนาดพัสดุ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(CONST_PART_MODEL)) > 50 Then
      Call MsgBox(GetMsg(Invalid_Data, "รุ่น" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(CONST_REMARK)) > 250 Then
      Call MsgBox(GetMsg(Invalid_Data, "หมายเหตุ" & str), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
      
   
ValidateImport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateImport")
   Err.Raise gErrhandler.LastErrNo, "ValidateImport", gErrhandler.LastErrMsg
End Function
Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SelectFile
   
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "CSV"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      'cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   iModeOld = iMode
   iMode = Add
   Set m_colClsPartOld = m_colClsPart
   Call Set_m_strOld
   Call ClearField
   Call ClearData
   Call SetMode(Me, Add)
   Call SetButton(Add)
   initStatus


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
  
   iModeOld = iMode
  
   Call MyCancelClick
   mLock.UnlockUI
   If Not txtMAKECODE.Enabled Then
      txtMAKECODE.Enabled = True
   End If
   txtMAKECODE.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyCancelClick()
On Error GoTo ErrHandle
   
   iMode = iModeOld
   
   Call Get_m_strOld
   Set m_colClsPart = m_colClsPartOld
      

   If iMode = Add Then
      iMode = Initial
      Call ClearField
      Call initStatus
   Else
      iMode = Ready
      'Call LoadAll
   End If

BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCancelClick")
   Err.Raise gErrhandler.LastErrNo, "MyCancelClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not MyDeleteClick Then
      mLock.UnlockUI
      If Not txtMAKECODE.Enabled Then
         txtMAKECODE.Enabled = True
      End If
      txtMAKECODE.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call ClearData
   Call ClearField
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   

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

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
   MyDeleteClick = False
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not DeleteData Then
         GoTo BEFORE_EXIT
      End If
   Else
      GoTo BEFORE_EXIT
   End If
   MyDeleteClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iModeOld = iMode
   iMode = edit
   Set m_colClsPartOld = m_colClsPart
   Call Set_m_strOld
   Call SetMode(Me, iMode)
   Call SetButton(edit)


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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Me.Hide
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim Errcode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   frmEMSS611p.pSCREEN_ID = SCREEN_ID
   frmEMSS611p.Show vbModal
   
   If frmEMSS611p.SelectPrint Then
      mMAKE_CODE = frmEMSS611p.make_code
      mMAKE_NAME = frmEMSS611p.MAKE_NAME
      mPART_CODE = frmEMSS611p.PART_CODE
      mPART_NAME = frmEMSS611p.PART_NAME
      Unload frmEMSS611p
      Screen.MousePointer = vbHourglass
      If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT
      Screen.MousePointer = vbDefault
   Else
      Unload frmEMSS611p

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


Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim ClsReport As Object
Dim pVSP As SVSP
Dim pSuccess As Boolean
   PrintReport = False
   Load frmPreview
   Set ClsReport = New clsRptEMSS634
   Set pVSP = frmPreview.mSVSP
   ClsReport.LET_VSP = pVSP
   ClsReport.make_code = mMAKE_CODE
   ClsReport.MAKE_NAME = mMAKE_NAME
   ClsReport.PART_CODE = mPART_CODE
   ClsReport.PART_NAME = mPART_NAME
   
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   pSuccess = ClsReport.PrintReport
   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   
BEFORE_EXIT:
   Set ClsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If Not MySaveClick Then
      GoTo BEFORE_EXIT
   End If
   
   If iMode <> Add Then
      iMode = Ready
   Else
      Call Clear_Set_m_strOld
      Call Get_m_strOld
      Call ClearField
      mOld_make_no = ""
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
   MySaveClick = False
   Set m_colClsPartOld = m_colClsPart
   Set m_colClsPart = Nothing
   Set m_colClsPart = New Collection
   If Not ValidateData Then GoTo BEFORE_EXIT
   Select Case iMode
      Case Add
         If Not AddData Then
            mLock.UnlockUI
            If Not txtMAKECODE.Enabled Then
               txtMAKECODE.Enabled = True
            End If
            txtMAKECODE.SetFocus
            Set m_colClsPart = m_colClsPartOld
            GoTo BEFORE_EXIT
         End If
         Call Clear_Set_m_strOld
      Case edit
         If Not EditData Then
            mLock.UnlockUI
            If Not txtMAKECODE.Enabled Then
               txtMAKECODE.Enabled = True
            End If
            txtMAKECODE.SetFocus
            Set m_colClsPart = m_colClsPartOld
            GoTo BEFORE_EXIT
         End If
         Call Set_m_strOld
   End Select
   
   Set m_colClsPartOld = m_colClsPart
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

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

Private Sub MySeachClick()
On Error GoTo ErrHandle


   iModeOld = iMode
   
   Screen.MousePointer = vbHourglass
   frmEMSS635.lMAKE_CODE = Trim$(txtMAKECODE.Text)
   frmEMSS635.ModeOld = iModeOld
   frmEMSS635.ShowParentForm = Me
   frmEMSS635.PrintData = True
   frmEMSS635.ShowPetrolGrade = True
   frmEMSS635.Show vbModal, Me
   If frmEMSS635.Choose Then
      'getdata[
      Call ClearData
      Call ClearField
      Set m_colClsPart = frmEMSS635.ColClsPart
      m_strPartTypeID = m_colClsPart.Item(1).PartTypeID
      m_strPartTypeCode = m_colClsPart.Item(1).PartTypeCode
      m_strPartModel = m_colClsPart.Item(1).PartModel
      m_strUnitID = m_colClsPart.Item(1).UnitID
      m_strUnitCode = m_colClsPart.Item(1).UnitCode
      m_strMakeID = m_colClsPart.Item(1).MakeID
      m_strMakeCode = m_colClsPart.Item(1).MakeCode
      m_strMakeName = m_colClsPart.Item(1).MakeName
      m_strPartID = m_colClsPart.Item(1).PartID
      m_FlagFuel = m_colClsPart.Item(1).FlagFuel
      
      Call LoadAll
      iMode = Ready
      strPartCodeOld = txtPARTCODE.Text
      sPartCodeOld = txtPARTCODE.Text
      sMakeCodeOld = txtMAKECODE.Text
      sMakeNameOld = txtMAKENAME.Text
      sPartIDOld = m_strPartID
      sMakeIDOld = m_strMakeID
   Else
      iMode = iModeOld
   End If
   mLock.UnlockUI
   If Not txtMAKECODE.Enabled Then
      txtMAKECODE.Enabled = True
   End If
   txtMAKECODE.SetFocus
   Call Unload(frmEMSS635)
   Set frmEMSS635 = Nothing


BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUpdStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView1_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   Call MyView2Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyView2Click()
On Error GoTo ErrHandle

   frmEMSS628.Show vbModal
   'getdata[
   If frmEMSS628.Choose Then
      m_strPartTypeID = frmEMSS628.TypeID
      m_strPartTypeCode = frmEMSS628.TypeCode
      txtPTypeCode.Text = frmEMSS628.TypeCode
      txtPTypeName.Text = frmEMSS628.TypeName
   End If
   ']
   Call Unload(frmEMSS628)
   Set frmEMSS628 = Nothing
   
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyView2Click")
   Err.Raise gErrhandler.LastErrNo, "MyView2Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdView3_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call MyView3Click
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyView3Click()
On Error GoTo ErrHandle
   frmEMSS633.Show vbModal
   'getdata[
   If frmEMSS633.Choose Then
      m_strUnitID = frmEMSS633.UnitID
      m_strUnitCode = frmEMSS633.UnitCode
      txtUnitCode.Text = frmEMSS633.UnitCode
      txtUnitName.Text = frmEMSS633.UnitName
   End If
   ']
   Call Unload(frmEMSS633)
   Set frmEMSS633 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyView3Click")
   Err.Raise gErrhandler.LastErrNo, "MyView3Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdView4_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call MyView4Click
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyView4Click()
On Error GoTo ErrHandle

   iModeOld = iMode

   frmEMSS629.SCREENNO = SCREEN_ID
   frmEMSS629.Show vbModal
   
   If frmEMSS629.Choose Then
      m_strMakeID = CStr(frmEMSS629.MakeID)
      txtMAKECODE.Text = frmEMSS629.MakeCode
      txtMAKENAME.Text = frmEMSS629.MakeName
      iMode = iModeOld
   Else
      iMode = iModeOld
   End If
  
   sMakeCodeOld = txtMAKECODE.Text
   sMakeNameOld = txtMAKENAME.Text
   sMakeIDOld = m_strMakeID
   Call Unload(frmEMSS629)
   Set frmEMSS629 = Nothing
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyView4Click")
   Err.Raise gErrhandler.LastErrNo, "MyView4Click", gErrhandler.LastErrMsg
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Activate()
On Error GoTo ErrHandle
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
   If on_first_load Then
      mLock.UnlockUI
      txtMAKECODE.SetFocus
      on_first_load = False
   End If
   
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
   
   mSCREEN_NO = SCREEN_ID '& "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   cmdSearch.tag = "SEARCH"
   cmdView1.tag = "SEARCH"
   cmdView2.tag = "ADD"
   cmdView3.tag = "ADD"
   cmdView4.tag = "SEARCH"
   cmdImport.tag = "IMPORT"
   cmdCannt.tag = OBJ_CODE
   on_first_load = True
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Set m_colClsPart = New Collection
   iMode = Initial
   Call InitForm_Style(Me, , True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   If Not SEC_GetPermission(SCREEN_ID, aPermission) Then GoTo BEFORE_EXIT
   chkPermission
   initStatus
   mOld_make_no = ""
   mOld_part_no = ""
   
   Call ShowPetrolGrade
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_colClsPart = Nothing
   Set frmEMSS634 = Nothing
   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle
   If txtMAKECODE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMAKECODE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'-------------------------------------------------------------------------------------------------
'                                           TextBox_Event
'-------------------------------------------------------------------------------------------------
Private Sub txtMakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
   
         If cmdView4.tag <> "ADD" Then
            If Not CheckKeyDown_Permission(cmdView1.tag, KeyCode) Then
               GoTo BEFORE_EXIT
            End If
         End If
   
      If Trim$(txtMAKECODE.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMAKECODE.Enabled And txtMAKECODE.Visible Then
            txtMAKECODE.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If Not GetMake() Then
            mLock.UnlockUI
            If txtMAKECODE.Enabled And txtMAKECODE.Visible Then
               txtMAKECODE.SetFocus
            End If
            mOld_make_no = ""
            GoTo BEFORE_EXIT
         End If
         sMakeCodeOld = txtMAKECODE.Text
         mOld_make_no = Trim$(txtMAKECODE.Text)
         strPartCodeOld = ""
         sPartCodeOld = ""
         sMakeNameOld = txtMAKENAME.Text
         sPartIDOld = ""
         sMakeIDOld = ""
         
         
         mLock.UnlockUI
         If txtPARTCODE.Enabled And txtPARTCODE.Visible And Trim$(txtPARTCODE.Text) = "" Then
            txtPARTCODE.SetFocus
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle

  If iMode <> edit And iMode <> Add Then
  
         txtMAKENAME.Text = ""
         mOld_make_no = ""
         
         If Trim$(sMakeCodeOld) <> "" Then
         
            If Trim$(txtMAKECODE.Text) <> Trim$(sMakeCodeOld) Then
               
               iMode = Initial
               Call SetMode(Me, iMode)
               Call SetButton(iMode)
               Call ClearField_ExceptMake
               Call ClearData
               sMakeCodeOld = ""
               m_strMakeName = ""
               
            End If
         End If
         If iMode = Ready Then
            iMode = Initial
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
         End If
  ElseIf iMode = edit Or iMode = Add Then
     If Trim$(sMakeCodeOld) <> "" Then
            If Trim$(txtMAKECODE.Text) <> Trim$(sMakeCodeOld) Then
               txtMAKENAME.Text = ""
               sMakeCodeOld = ""
               m_strMakeName = ""
               
            End If
      End If
      
  End If
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPartCode_Change()
On Error GoTo ErrHandle
      
 If iMode <> edit And iMode <> Add Then
   mOld_part_no = ""
   If Trim$(sPartCodeOld) <> "" Then
      If Trim$(txtPARTCODE.Text) <> Trim$(sPartCodeOld) Then
          iMode = Initial
          Call SetMode(Me, iMode)
          Call SetButton(iMode)
          Call ClearField_ExceptPartMake
'          Call ClearData
'          mLock.UnlockUI
'          If txtPartCode.Enabled And txtPartCode.Visible Then
'             txtPartCode.SetFocus
'          End If
           sPartCodeOld = ""
      End If
   End If
 End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_GotFocus()
On Error GoTo ErrHandle
   If txtPARTCODE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPARTCODE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   sLastSelCursor = txtPARTCODE.SelStart
   
  If KeyCode = vbKeyReturn And iMode = Initial Then
'------------------------------------------------------------------------------------------------
'-----  Check Validation  -----  Check Validation  -----  Check Validation  -----  Check Validati
'------------------------------------------------------------------------------------------------
      
      If Not CheckKeyDown_Permission(cmdView1.tag, KeyCode) Then
         GoTo BEFORE_EXIT
      End If
      
      
      If Trim$(txtMAKECODE.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMAKECODE.Enabled And txtMAKECODE.Visible Then
            txtMAKECODE.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If m_strMakeID = "" And sMakeIDOld = "" Then
         Call MsgBox(GetMsg(No_Data_Match, lblData(5).Caption, "ไม่มีรายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMAKECODE.Enabled And txtMAKECODE.Visible Then
            txtMAKECODE.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf m_strMakeID = "" And sMakeIDOld <> "" Then
         m_strMakeID = sMakeIDOld
      End If
      If Trim$(txtPARTCODE.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPARTCODE.Enabled And txtPARTCODE.Visible Then
            txtPARTCODE.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
'------------------------------------------------------------------------------------------------
      If Trim$(mOld_part_no) <> Trim$(txtPARTCODE.Text) Then
         If Not GetData() Then
            If Trim$(m_strPartID) = "" Then
               iMode = Initial
               Call ClearField_ExceptMake
               sPartCodeOld = ""
               sPartIDOld = ""
               m_strPartID = ""
               mLock.UnlockUI
               If txtPARTCODE.Enabled And txtPARTCODE.Visible Then
                  txtPARTCODE.SetFocus
               End If
               GoTo BEFORE_EXIT
            Else
               iMode = Initial
               m_strMakeID = sMakeIDOld
               mLock.UnlockUI
               If txtPARTCODE.Enabled And txtPARTCODE.Visible Then
                  txtPARTCODE.SetFocus
               End If
               mOld_part_no = ""
               strPartCodeOld = ""
               sPartCodeOld = ""
               sPartIDOld = ""
               GoTo BEFORE_EXIT
            End If
          Else
             strPartCodeOld = txtPARTCODE.Text
             mOld_part_no = Trim$(txtPARTCODE.Text)
             sPartCodeOld = txtPARTCODE.Text
             sMakeCodeOld = txtMAKECODE.Text
             sMakeNameOld = txtMAKENAME.Text
             sPartIDOld = m_strPartID
             sMakeIDOld = m_strMakeID
             Call LoadAll
             iMode = Ready
             mLock.UnlockUI
             If txtPARTCODE.Enabled And txtPARTCODE.Visible Then
                txtPARTCODE.SetFocus
             End If
          End If
       End If
   End If   'If KeyAscii = 13
   
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartName_GotFocus()
On Error GoTo ErrHandle
   If txtPARTNAME.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPARTNAME)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub txtPModel_GotFocus()
On Error GoTo ErrHandle
   If txtPModel.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPModel)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPModel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPModel_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPModel_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPSize_GotFocus()
On Error GoTo ErrHandle
   If txtPSize.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPSize)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPSize_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_GotFocus()
On Error GoTo ErrHandle
   If txtPTypeCode.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPTypeCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 Then
        
        If cmdView2.tag <> "ADD" Then
            If Not CheckKeyPress_Permission(cmdView2.tag, KeyAscii) Then
               GoTo BEFORE_EXIT
            End If
        End If
   
      If Trim$(txtPTypeCode.Text) = "" Then
'         Call ClearPartType
         mLock.UnlockUI
         If txtPTypeCode.Enabled And txtPTypeCode.Visible Then
            txtPTypeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If Not GetPartType() Then
'            Call ClearPartType
            mLock.UnlockUI
            If txtPTypeCode.Enabled And txtPTypeCode.Visible Then
               txtPTypeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            If Trim$(txtPTypeCode.Text) = PART_TYPE_FUEL Then
               If iMode = Add Or iMode = edit Then
                  chkFuel.Enabled = True
               End If
            End If
         End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_Change()
On Error GoTo ErrHandle
   Call ClearPartType
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 Then
        
        If cmdView3.tag <> "ADD" Then
            If Not CheckKeyPress_Permission(cmdView3.tag, KeyAscii) Then
               GoTo BEFORE_EXIT
            End If
        End If
        
      If Trim$(txtUnitCode.Text) = "" Then
'         Call ClearUnit
         mLock.UnlockUI
         If txtUnitCode.Enabled And txtUnitCode.Visible Then
            txtUnitCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If Not GetUnit() Then
'            Call ClearUnit
            mLock.UnlockUI
            If txtUnitCode.Enabled And txtUnitCode.Visible Then
               txtUnitCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If txtRemark.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtRemark)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitCode_Change()
On Error GoTo ErrHandle
   Call ClearUnit
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearData()
On Error GoTo ErrHandle
'   Set m_colClsPart = Nothing
   Set m_colClsPartOld = Nothing
   sMakeCodeOld = ""
   sPartCodeOld = ""
   sMakeNameOld = ""
   sPartIDOld = ""
   sMakeIDOld = ""
   m_strMakeID = ""
   m_strPartID = ""
   Call ShowPetrolGrade
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   For Each obj In Me
'       If (TypeOf obj Is SmartTextBox) Or (TypeOf obj Is ComboBox) Then
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   cboStatus.listindex = 0
   Call ShowPetrolGrade
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearPartType()
On Error GoTo ErrHandle
   txtPTypeName.Text = ""
   chkFuel.Visible = False
'   m_strPartTypeID = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearPartType")
   Err.Raise gErrhandler.LastErrNo, "ClearPartType", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUnit()
On Error GoTo ErrHandle
   txtUnitName.Text = ""
'   m_strUnitID = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUnit")
   Err.Raise gErrhandler.LastErrNo, "ClearUnit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMake()
On Error GoTo ErrHandle
   txtMAKENAME.Text = ""
   m_strMakeID = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMake")
   Err.Raise gErrhandler.LastErrNo, "ClearMake", gErrhandler.LastErrMsg
End Sub

Private Sub LoadAll()
On Error GoTo ErrHandle
   If m_colClsPart Is Nothing Then
      GoTo BEFORE_EXIT
   Else
      If Not m_colClsPart.count > 0 Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Set m_colClsPartOld = m_colClsPart
   Set m_colClsPart = Nothing
   Set m_colClsPart = New Collection
   Set m_colClsPart = m_colClsPartOld
      
   txtPARTCODE.Text = m_colClsPart.Item(1).PartCode
   txtPARTNAME.Text = m_colClsPart.Item(1).PartName
   txtPTypeCode.Text = m_colClsPart.Item(1).PartTypeCode
   txtPTypeName.Text = m_colClsPart.Item(1).PartTypeName
   txtUnitCode.Text = m_colClsPart.Item(1).UnitCode
   txtUnitName.Text = m_colClsPart.Item(1).UnitName
   txtPSize.Text = m_colClsPart.Item(1).PartSize
   
   If m_colClsPart.Item(1).PartTypeCode = PART_TYPE_FUEL Then

      chkFuel.Visible = False 'True
      If m_FlagFuel = "Y" Then
         chkFuel.value = checked
      Else
         chkFuel.value = Unchecked
      End If
   End If
   
   If m_strMakeCode <> "" Then
      txtMAKECODE.Text = m_strMakeCode
   Else
      txtMAKECODE.Text = m_colClsPart.Item(1).MakeCode
   End If
   
   If m_strMakeName <> "" Then
      txtMAKENAME.Text = m_strMakeName
'   Else
'      txtMakeName.Text = m_colClsPart.Item(1).MakeName
   End If
   
   If m_strPartModel <> "" Then
      txtPModel.Text = m_strPartModel
   Else
      txtPModel.Text = m_colClsPart.Item(1).PartModel
   End If
      
   txtRemark.Text = m_colClsPart.Item(1).REMARK
   'initStatus
   Select Case m_colClsPart.Item(1).Status
      Case "Y": cboStatus.Text = PART_STATUS_DESC_Y
      Case "N": cboStatus.Text = PART_STATUS_DESC_N
      Case "P": cboStatus.Text = PART_STATUS_DESC_P
      Case "W": cboStatus.Text = PART_STATUS_DESC_W
      
   End Select
      

   txtUserCreate.Text = m_colClsPart.Item(1).CrUser
   txtDateCreate.Text = m_colClsPart.Item(1).CrDate
   txtUserModify.Text = m_colClsPart.Item(1).UUser
   txtDateModify.Text = m_colClsPart.Item(1).UDate
   Call ShowPetrolGrade(m_colClsPart.Item(1).PetrolGradeCode, m_colClsPart.Item(1).PetrolGradeOrder)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAll")
   Err.Raise gErrhandler.LastErrNo, "LoadAll", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   mLock.UnlockUI
   If txtPTypeName.Text <> "" Then
      If txtPTypeCode.Text = PART_TYPE_FUEL Then
         chkFuel.Visible = False 'True
      Else
         chkFuel.Visible = False
      End If
   Else
      chkFuel.Visible = False
   End If
   Select Case p_iActMode
      Case Initial
         'CommandButton
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         cmdView1.Enabled = cBoolTag(cmdView1.tag)
         cmdView2.Enabled = False
         cmdView3.Enabled = False
         cmdView4.Enabled = cBoolTag(cmdView1.tag)
         
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtPARTCODE.Locked = False
         txtMAKECODE.Locked = False
         'Checkbox
         cboStatus.Enabled = False
         
         fraToFile.Visible = True
         cmdImport.Visible = True
         fraToFile.Enabled = True
         cmdImport.Enabled = cBoolTag(cmdImport.tag)
         chkToFile.Enabled = True
         txtToFile.Enabled = True
         cmdToFile.Enabled = True
         cboStatus.Enabled = False
         If chkFuel.Visible Then
            chkFuel.Enabled = False
         End If
      Case Add
         cmdView4.tag = "ADD"
         cmdView3.tag = "ADD"
         cmdView2.tag = "ADD"
         cmdView1.Enabled = False
         cmdView2.Enabled = cBoolTag(cmdView2.tag)
         cmdView3.Enabled = cBoolTag(cmdView3.tag)
         cmdView4.Enabled = cBoolTag(cmdView4.tag)
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         
         If txtMAKECODE.Visible And txtMAKECODE.Enabled And txtMAKECODE.Text = "" Then
            mLock.UnlockUI
            txtMAKECODE.SetFocus
         End If
         'Checkbox
         If HAS_PERMI Then
            cboStatus.listindex = 0 'OPTION_Y
            cboStatus.Enabled = True
         Else
            cboStatus.listindex = 3 'OPTION_W
            cboStatus.Enabled = False
         End If
         
        ' chkStatus.value = 1
         
         fraToFile.Visible = False
         cmdImport.Visible = False
         fraToFile.Enabled = True
         cmdImport.Enabled = cBoolTag(cmdImport.tag)
         chkToFile.Enabled = True
         txtToFile.Enabled = True
         cmdToFile.Enabled = True
         
         chkToFile.value = 0
         txtToFile.Text = ""
      Case edit
         cmdView4.tag = "EDIT"
         cmdView3.tag = "EDIT"
         cmdView2.tag = "EDIT"
         cmdView1.Enabled = cBoolTag(cmdView1.tag)
         cmdView2.Enabled = cBoolTag(cmdView2.tag)
         cmdView3.Enabled = cBoolTag(cmdView3.tag)
         cmdView4.Enabled = cBoolTag(cmdView4.tag)
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         If txtMAKECODE.Visible And txtMAKECODE.Enabled And txtMAKECODE.Text = "" Then
            mLock.UnlockUI
            txtMAKECODE.SetFocus
         End If
         'Checkbox
         If HAS_PERMI Then
            cboStatus.Enabled = True
         Else
            cboStatus.Enabled = False
         End If
         
         fraToFile.Visible = False
         cmdImport.Visible = False
         fraToFile.Enabled = True
         cmdImport.Enabled = cBoolTag(cmdImport.tag)
         chkToFile.Enabled = True
         txtToFile.Enabled = True
         cmdToFile.Enabled = True
         
         If chkFuel.Visible Then
            chkFuel.Enabled = True
         End If

      Case Ready
         cmdView4.tag = "SEARCH"
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         cmdView1.Enabled = cBoolTag(cmdView1.tag)
         cmdView2.Enabled = False
         cmdView3.Enabled = False
         cmdView4.Enabled = cBoolTag(cmdView4.tag)
         
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtPARTCODE.Locked = False
         txtMAKECODE.Locked = False
         'Checkbox
'         If chkStatus.enabled Then
'            chkStatus.enabled = False
'         End If

         fraToFile.Visible = True
         cmdImport.Visible = True
         fraToFile.Enabled = True
         cmdImport.Enabled = cBoolTag(cmdImport.tag)
         chkToFile.Enabled = True
         txtToFile.Enabled = True
         cmdToFile.Enabled = True
         cboStatus.Enabled = False
         chkFuel.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim o_Part As clsPart
   Set o_Part = New clsPart
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If Trim$(m_strMakeID) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMAKECODE.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtMAKECODE.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMAKECODE.SetFocus
      GoTo BEFORE_EXIT
   End If
   If (Trim$(txtMAKECODE.Text) <> "" And Trim$(txtMAKENAME.Text) = "") Then
      Call MsgBox(GetMsg(No_Data_Match, lblData(5).Caption, "ไม่มีรายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMAKECODE.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPARTCODE.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPARTCODE.SetFocus
      GoTo BEFORE_EXIT
   ElseIf InStr(txtPARTCODE.Text, ";") > 0 Then
      MsgBox GetMsg(Invalid_Data, lblData(0).Caption, " หมายเลขพัสดุต้องไม่มีอักขระ ';' อยู่"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPARTCODE.Enabled Then
         txtPARTCODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPARTNAME.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(1).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPARTNAME.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPTypeCode.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(2).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If (Trim$(txtPTypeCode.Text) <> "" And Trim$(txtPTypeName.Text) = "") Then
      Call MsgBox(GetMsg(No_Data_Match, lblData(2).Caption, "ไม่มีรายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPTypeName.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(2).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtUnitCode.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtUnitCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If (Trim$(txtUnitCode.Text) <> "" And Trim$(txtUnitName.Text) = "") Then
      Call MsgBox(GetMsg(No_Data_Match, lblData(3).Caption, "ไม่มีรายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtUnitCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboStatus.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(8).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboStatus.Enabled Then cboStatus.SetFocus
      GoTo BEFORE_EXIT
   End If


   
'   If Trim$(txtPSize.Text) = "" Then
'      Call MsgBox(GetMsg(Missing_Data, lblData(4).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtPSize.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not Len(m_strMakeID) > 0 Then
'      Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If iMode = edit Then
'      If m_colClsPartOld.Item(1).PartID <> "" Then
'         o_Part.PartID = m_colClsPartOld.Item(1).PartID
'      Else
'         o_Part.PartID = m_strPartID
'      End If
       If m_strPartID <> "" Then
          o_Part.PartID = m_strPartID
       Else
          o_Part.PartID = m_colClsPartOld.Item(1).PartID
       End If
   End If
   o_Part.PartCode = Trim$(txtPARTCODE.Text)
   o_Part.PartName = Trim$(txtPARTNAME.Text)
   If m_strPartTypeID <> "" Then
      o_Part.PartTypeID = CLng(m_strPartTypeID)
   Else
      o_Part.PartTypeID = 0
   End If
   o_Part.PartTypeCode = Trim$(txtPTypeCode.Text)
   o_Part.PartTypeName = Trim$(txtPTypeName.Text)
   If m_strUnitID <> "" Then
      o_Part.UnitID = CLng(m_strUnitID)
   Else
      o_Part.UnitID = 0
   End If
   o_Part.UnitCode = Trim$(txtUnitCode.Text)
   o_Part.UnitName = Trim$(txtUnitName.Text)
   o_Part.PartSize = Trim$(txtPSize.Text)
   If m_strMakeID <> "" Then
      o_Part.MakeID = CLng(m_strMakeID)
   Else
      o_Part.MakeID = 0
   End If
   o_Part.MakeCode = Trim$(txtMAKECODE.Text)
   o_Part.MakeName = Trim$(txtMAKENAME.Text)
   o_Part.PartModel = Trim$(txtPModel.Text)
   o_Part.REMARK = Trim$(txtRemark.Text)
'   If chkStatus.value = 0 Then
'      o_Part.Status = "N"
'   Else
'      o_Part.Status = "Y"
'   End If
   m_colClsPart.Add o_Part
'------------------------------------------------------------------------------------------------
   ValidateData = True
BEFORE_EXIT:
   Set o_Part = Nothing
   Exit Function
ErrHandle:
   Set o_Part = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'################################################################################################
'#####  Call Service Function  #####  Call Service Function  #####  Call Service Function  ######
'################################################################################################
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sCode As String, sName As String, sPTypeID As String
Dim sUnitID As String, sPSize As String, sMakeID As String, sPModel As String
Dim sMark As String, sSTATUS As String
Dim sData As String
Dim sFlagFuel As String
   AddData = False

'   sCode = m_colClsPart.Item(1).PartCode
'   sName = m_colClsPart.Item(1).PartName
'   sPTypeID = m_colClsPart.Item(1).PartTypeID
'   sUnitID = m_colClsPart.Item(1).UnitID
'   sPSize = m_colClsPart.Item(1).PartSize
'   sMakeID = m_colClsPart.Item(1).MakeID
'   sPModel = m_colClsPart.Item(1).PartModel
'   sMark = m_colClsPart.Item(1).REMARK
'   sStatus = m_colClsPart.Item(1).STATUS
      
   sCode = Trim$(txtPARTCODE.Text)
   sName = Trim$(txtPARTNAME.Text)
   sPTypeID = m_strPartTypeID
   sUnitID = m_strUnitID
   sPSize = txtPSize.Text
   sMakeID = m_strMakeID
   sPModel = Trim$(txtPModel.Text)
   sMark = Trim$(txtRemark.Text)
   
   Select Case cboStatus.Text
     Case PART_STATUS_DESC_Y: sSTATUS = "Y"
     Case PART_STATUS_DESC_N: sSTATUS = "N"
     Case PART_STATUS_DESC_P: sSTATUS = "P"
     Case PART_STATUS_DESC_W: sSTATUS = "W"
     Case Else: GoTo BEFORE_EXIT
   End Select
   
'   If chkStatus.value = 1 Then
'      sStatus = "Y"
'   Else
'      sStatus = "N"
'   End If

   sFlagFuel = "N"
   If chkFuel.Visible Then
      If chkFuel.value = 1 Then
         sFlagFuel = "Y"
      Else
         sFlagFuel = "N"
      End If
   End If
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Error "): GoTo BEFORE_EXIT"
   If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_FUEL", sFlagFuel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", sPTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "UNIT_ID", sUnitID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_SIZE", sPSize) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", sMakeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_MODEL", sPModel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT



   
   
   If Not CallService(gSASc, "E6_InsPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sCode As String, sName As String, sPTypeID As String
Dim sUnitID As String, sPSize As String, sMakeID As String, sPModel As String
Dim sMark As String, sSTATUS As String
Dim sID As String
Dim sData As String
Dim sFlagFuel As String
   EditData = False
'   sID = m_colClsPart.Item(1).PartID
'   sCode = m_colClsPart.Item(1).PartCode
'   sName = m_colClsPart.Item(1).PartName
'   'sPTypeID = m_colClsPart.Item(1).PTypeID
'   sPTypeID = m_strPartTypeID
'   'sUnitID = m_colClsPart.Item(1).UnitID
'   sUnitID = m_strUnitID
'   sPSize = m_colClsPart.Item(1).PartSize
'   'sMakeID = m_colClsPart.Item(1).MakeID
'   sMakeID = m_strMakeID
'   sPModel = m_colClsPart.Item(1).PartModel
'   sMark = m_colClsPart.Item(1).REMARK
'   sStatus = m_colClsPart.Item(1).STATUS
    
   sID = m_strPartID
   sCode = Trim$(txtPARTCODE.Text)
   sName = Trim$(txtPARTNAME.Text)
   
   If sMakeCodeOld <> Trim$(txtMAKECODE.Text) Then
      Call MsgBox(GetMsg(Missing_Data, lblData(5).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMAKECODE.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (m_strPartTypeID <> "") And (m_strPartTypeCode <> txtPTypeCode.Text) Then
      Call MsgBox(GetMsg(Missing_Data, lblData(2).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   sPTypeID = m_strPartTypeID
   
   If (m_strUnitID <> "") And (m_strUnitCode <> txtUnitCode.Text) Then
      Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtUnitCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   sUnitID = m_strUnitID
   
   sPSize = txtPSize.Text
   sMakeID = m_strMakeID
   sPModel = txtPModel.Text
   sMark = txtRemark.Text
   Select Case cboStatus.Text
     Case PART_STATUS_DESC_Y: sSTATUS = "Y"
     Case PART_STATUS_DESC_N: sSTATUS = "N"
     Case PART_STATUS_DESC_P: sSTATUS = "P"
     Case PART_STATUS_DESC_W: sSTATUS = "W"
     Case Else: GoTo BEFORE_EXIT
   End Select
   
   sFlagFuel = "N"
   If chkFuel.Visible Then
      If chkFuel.value = 1 Then
         sFlagFuel = "Y"
      Else
         sFlagFuel = "N"
      End If
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_FUEL", sFlagFuel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", sPTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "UNIT_ID", sUnitID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_SIZE", sPSize) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", sMakeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_MODEL", sPModel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_UpdPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, lngOutCode, , , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   txtUserModify.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   txtDateModify.Text = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
   
   EditData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sID As String
Dim sData As String
   DeleteData = False
   If m_colClsPart.Item(1).PartID <> "" And m_colClsPart.Item(1).PartID <> "0" Then
      sID = m_colClsPart.Item(1).PartID
   Else
      sID = m_strPartID
   End If
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_DelPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSASc, lngOutCode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sPCode As String, sMCode As String
Dim sOutput As String
Dim o_Part As clsPart

   GetData = False
   
   If (Trim$(txtPARTCODE.Text) = "" Or m_strMakeID = "") Then
      GoTo BEFORE_EXIT
   End If
   
   sPCode = txtPARTCODE.Text
   sMCode = m_strMakeID

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", sMCode) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   Set o_Part = New clsPart
   Set m_colClsPart = Nothing
   Set m_colClsPart = New Collection
   m_strPartID = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   o_Part.PartCode = gSASc.SASDGetValue(lngOutCode, "PART_CODE[0]")
   o_Part.PartName = gSASc.SASDGetValue(lngOutCode, "PART_NAME[0]")
   o_Part.PartTypeID = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_ID[0]")
   
   m_strPartTypeID = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_ID[0]")
   m_strPartTypeCode = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   
   o_Part.PartTypeCode = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   o_Part.PartTypeName = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   o_Part.UnitID = gSASc.SASDGetValue(lngOutCode, "UNIT_ID[0]")
   
   m_strUnitID = gSASc.SASDGetValue(lngOutCode, "UNIT_ID[0]")
   m_strUnitCode = gSASc.SASDGetValue(lngOutCode, "UNIT_CODE[0]")
   
   o_Part.UnitCode = gSASc.SASDGetValue(lngOutCode, "UNIT_CODE[0]")
   o_Part.UnitName = gSASc.SASDGetValue(lngOutCode, "UNIT_SHORT_NAME[0]")
   o_Part.PartSize = gSASc.SASDGetValue(lngOutCode, "PART_SIZE[0]")
'   o_Part.MakeID = CLng(gSASc.SASDGetValue(lngOutCode, "MAKE_ID[0]"))
'   o_Part.MakeCode = gSASc.SASDGetValue(lngOutCode, "MAKE_CODE[0]")
'   o_Part.MakeName = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")
   
   m_strMakeCode = txtMAKECODE.Text
   m_strMakeName = txtMAKENAME.Text

   m_strPartModel = gSASc.SASDGetValue(lngOutCode, "PART_MODEL[0]")
   o_Part.REMARK = gSASc.SASDGetValue(lngOutCode, "REMARK[0]")
   o_Part.Status = gSASc.SASDGetValue(lngOutCode, "STATUS[0]")
   o_Part.CrUser = gSASc.SASDGetValue(lngOutCode, "CREATE_USER[0]")
   o_Part.CrDate = BCDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]"))
   o_Part.UUser = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER[0]")
   o_Part.UDate = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]"))
   o_Part.PetrolGradeCode = gSASc.SASDGetValue(lngOutCode, "PETROL_GRADE_CODE[0]")
   o_Part.PetrolGradeOrder = gSASc.SASDGetValue(lngOutCode, "PETROL_GRADE_ORDER[0]")
   Call m_colClsPart.Add(o_Part)
   
   If o_Part.PartTypeCode = PART_TYPE_FUEL Then
      Dim FlagFuel As String
      FlagFuel = gSASc.SASDGetValue(lngOutCode, "FLAG_FUEL[0]")
      m_FlagFuel = FlagFuel
      chkFuel.Visible = False 'True
      If FlagFuel = "Y" Then
         chkFuel.value = checked
      End If
   End If

   GetData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function GetPartType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetPartType = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtPTypeCode.Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetPartType", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   m_strPartTypeID = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_ID[0]")
   m_strPartTypeCode = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   txtPTypeName.Text = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   
   If txtPTypeCode.Text = PART_TYPE_FUEL Then
      Dim FlagFuel As String
      FlagFuel = gSASc.SASDGetValue(lngOutCode, "FLAG_FUEL[0]")
      chkFuel.Visible = False 'True
      If FlagFuel = "Y" Then
         chkFuel.value = checked
      Else
         chkFuel.value = Unchecked
      End If
   End If

   GetPartType = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPartType")
   Err.Raise gErrhandler.LastErrNo, "GetPartType", gErrhandler.LastErrMsg
End Function

Private Function GetUnit() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetUnit = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtUnitCode.Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "UNIT_CODE", sCode) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetUnit", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   m_strUnitID = gSASc.SASDGetValue(lngOutCode, "UNIT_ID[0]")
   m_strUnitCode = gSASc.SASDGetValue(lngOutCode, "UNIT_CODE[0]")
   txtUnitCode.Text = gSASc.SASDGetValue(lngOutCode, "UNIT_CODE[0]")
   txtUnitName.Text = gSASc.SASDGetValue(lngOutCode, "UNIT_SHORT_NAME[0]")
   
   GetUnit = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUnit")
   Err.Raise gErrhandler.LastErrNo, "GetUnit", gErrhandler.LastErrMsg
End Function

Private Function GetMake() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetMake = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtMAKECODE.Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sCode) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   m_strMakeID = gSASc.SASDGetValue(lngOutCode, "MAKE_ID[0]")
   txtMAKENAME.Text = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")
   

   GetMake = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   Err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function

Private Sub txtUnitCode_GotFocus()
On Error GoTo ErrHandle
   If txtUnitCode.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtUnitCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Set_m_strOld()
On Error GoTo ErrHandle
   
       
    m_strMakeName_Old = m_strMakeName
    m_strMakeCode_Old = m_strMakeCode
    m_strPartTypeID_Old = m_strPartTypeID
    m_strPartModel_Old = m_strPartModel
    m_strPartTypeCode_Old = m_strPartTypeCode
    m_strUnitID_Old = m_strUnitID
    m_strUnitCode_Old = m_strUnitCode
    m_strMakeID_Old = m_strMakeID
    m_strPartID_Old = m_strPartID

    txtMakeCode_Old = txtMAKECODE.Text
    txtMakeName_Old = txtMAKENAME.Text
    txtPartCode_Old = txtPARTCODE.Text
    txtPartName_Old = txtPARTNAME.Text
    txtPTypeCode_Old = txtPTypeCode.Text
    txtPTypeName_Old = txtPTypeName.Text
    txtUnitCode_Old = txtUnitCode.Text
    txtUnitName_Old = txtUnitName.Text
    txtPSize_Old = txtPSize.Text
    txtPModel_Old = txtPModel.Text
    txtRemark_Old = txtRemark.Text
  '  chkStatus_Old = chkStatus.value
   cboStatus_old = cboStatus.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_m_strOld")
   Err.Raise gErrhandler.LastErrNo, "Set_m_strOld", gErrhandler.LastErrMsg
End Sub

Private Sub Get_m_strOld()
On Error GoTo ErrHandle

    m_strMakeName = m_strMakeName_Old
    m_strMakeCode = m_strMakeCode_Old
    m_strPartTypeID = m_strPartTypeID_Old
    m_strPartModel = m_strPartModel
    m_strPartTypeCode = m_strPartTypeCode_Old
    m_strUnitID = m_strUnitID_Old
    m_strUnitCode = m_strUnitCode_Old
    m_strMakeID = m_strMakeID_Old
    m_strPartID = m_strPartID_Old
    
    txtMAKECODE.Text = txtMakeCode_Old
    txtMAKENAME.Text = txtMakeName_Old
    txtPARTCODE.Text = txtPartCode_Old
    txtPARTNAME.Text = txtPartName_Old
    txtPTypeCode.Text = txtPTypeCode_Old
    txtPTypeName.Text = txtPTypeName_Old
    txtUnitCode.Text = txtUnitCode_Old
    txtUnitName.Text = txtUnitName_Old
    txtPSize.Text = txtPSize_Old
    txtPModel.Text = txtPModel_Old
    txtRemark.Text = txtRemark_Old
    'chkStatus.value = chkStatus_Old
  
    sPartCodeOld = txtPARTCODE.Text
    sMakeCodeOld = txtMAKECODE.Text
    sMakeNameOld = txtMAKENAME.Text
    sPartIDOld = m_strPartID
    sMakeIDOld = m_strMakeID
    cboStatus.Text = cboStatus_old


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_m_strOld")
   Err.Raise gErrhandler.LastErrNo, "Set_m_strOld", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_Set_m_strOld()
On Error GoTo ErrHandle
    txtMakeCode_Old = ""
    txtMakeName_Old = ""
    txtPartCode_Old = ""
    txtPartName_Old = ""
    txtPTypeCode_Old = ""
    txtPTypeName_Old = ""
    txtUnitCode_Old = ""
    txtUnitName_Old = ""
    txtPSize_Old = ""
    txtPModel_Old = ""
    txtRemark_Old = ""
    chkStatus_Old = 0
    
    m_strMakeName_Old = ""
    m_strMakeCode_Old = ""
    m_strPartTypeID_Old = ""
    m_strPartModel_Old = ""
    m_strPartTypeCode_Old = ""
    m_strUnitID_Old = ""
    m_strUnitCode_Old = ""
    m_strMakeID_Old = ""
    m_strPartID_Old = ""
    Call ShowPetrolGrade
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Set_m_strOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Nothing() As Boolean
On Error GoTo ErrHandle
Dim obj As Object

Check_Nothing = True

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           If obj.Text <> "" Then
              Check_Nothing = False
           End If
       End If
   Next obj
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Nothing")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub ClearField_ExceptMake()
On Error GoTo ErrHandle
Dim obj As Object
Dim strMakeCode As String
Dim strMakeName As String
            'strMakeCode = txtMakeCode.Text
            strMakeName = txtMAKENAME.Text
            For Each obj In Me
                If (TypeOf obj Is SmartTextBox) Then
                  If obj.Name <> "txtMakeCode" Then
                    obj.Text = ""
                  End If
                End If
            Next obj
            'txtMakeCode.Text = strMakeCode
            txtMAKENAME.Text = strMakeName
            Call ShowPetrolGrade
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptMake")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearField_ExceptPartMake()
On Error GoTo ErrHandle
Dim obj As Object
Dim strMakeCode As String
Dim strMakeName As String
            'strMakeCode = txtMakeCode.Text
            strMakeName = txtMAKENAME.Text
            For Each obj In Me
                If (TypeOf obj Is SmartTextBox) Then
                  If (obj.Name <> "txtMakeCode") And (obj.Name <> "txtPartCode") Then
                    obj.Text = ""
                  End If
                End If
            Next obj
            'txtMakeCode.Text = strMakeCode
            txtMAKENAME.Text = strMakeName
            Call ShowPetrolGrade
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptPartMake")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub chkPermission()
On Error GoTo ErrHandle
   Dim i As Integer
   HAS_PERMI = False
   cboStatus.listindex = -1
   For i = 0 To UBound(aPermission)
      If aPermission(i).ObjectCode = OBJ_CODE And aPermission(i).Status = "1" Then
         HAS_PERMI = True
         GoTo BEFORE_EXIT
      End If
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkPermission")
   Err.Raise gErrhandler.LastErrNo, "chkPermission", gErrhandler.LastErrMsg
End Sub
Private Sub initStatus()
On Error GoTo ErrHandle
   With cboStatus
      .Clear
      .AddItem PART_STATUS_DESC_Y '0
      .AddItem PART_STATUS_DESC_N '1
      .AddItem PART_STATUS_DESC_P '2
      .AddItem PART_STATUS_DESC_W '3
   End With
   
   
   If HAS_PERMI Then
      cboStatus.listindex = 0 'OPTION_Y
   Else
      cboStatus.listindex = 3 'OPTION_W
      cboStatus.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initStatus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPetrolGrade(Optional ByVal pPetrolGradeCode As String = "", Optional ByVal pPetrolGradeOrder As String = "")
On Error GoTo ErrHandle
   If pPetrolGradeCode = "" Then
      lblPetrolGradeCode.Visible = False
      txtPetrolGradeCode.Visible = False
   Else
      lblPetrolGradeCode.Visible = True
      txtPetrolGradeCode.Visible = True
   End If

   If pPetrolGradeOrder = "" Then
      lblPetrolGradeOrder.Visible = False
      txtPetrolGradeOrder.Visible = False
   Else
      lblPetrolGradeOrder.Visible = True
      txtPetrolGradeOrder.Visible = True
   End If
   
   txtPetrolGradeCode.Text = pPetrolGradeCode
   txtPetrolGradeOrder.Text = pPetrolGradeOrder
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPetrolGrade")
   Err.Raise gErrhandler.LastErrNo, "ShowPetrolGrade", gErrhandler.LastErrMsg
End Sub
