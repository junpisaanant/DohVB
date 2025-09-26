VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS237 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7260
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint1 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   3840
      TabIndex        =   20
      Top             =   6690
      Width           =   915
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   25
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Top             =   6690
      Width           =   915
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   960
      TabIndex        =   17
      Top             =   6690
      Width           =   915
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   1920
      TabIndex        =   18
      Top             =   6690
      Width           =   915
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   24
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   32
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2880
      TabIndex        =   19
      Top             =   6690
      Visible         =   0   'False
      Width           =   915
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6705
      Left            =   0
      TabIndex        =   33
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   4995
         Left            =   840
         TabIndex        =   0
         Top             =   720
         Width           =   10095
         Begin EMS.SmartTextBox txtMonthRateStep 
            Height          =   315
            Left            =   8520
            TabIndex        =   11
            Top             =   1560
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.CommandButton cmdDelDrivePosition 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   8160
            TabIndex        =   13
            Top             =   2520
            Width           =   1455
         End
         Begin VB.CommandButton cmdAddDrivePosition 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   8160
            TabIndex        =   12
            Top             =   2040
            Width           =   1455
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   2025
            Left            =   2400
            TabIndex        =   54
            Top             =   2040
            Width           =   5655
            _ExtentX        =   9975
            _ExtentY        =   3572
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS237.frx":0000
            Column(2)       =   "frmEMSS237.frx":01A4
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS237.frx":02FC
            FormatStyle(2)  =   "frmEMSS237.frx":0458
            FormatStyle(3)  =   "frmEMSS237.frx":0508
            FormatStyle(4)  =   "frmEMSS237.frx":05BC
            FormatStyle(5)  =   "frmEMSS237.frx":0694
            FormatStyle(6)  =   "frmEMSS237.frx":074C
            ImageCount      =   0
            PrinterProperties=   "frmEMSS237.frx":082C
         End
         Begin EMS.SmartTextBox txtEcoLifeDoh 
            Height          =   315
            Left            =   2400
            TabIndex        =   9
            Top             =   1560
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEcoLifeMof 
            Height          =   315
            Left            =   5880
            TabIndex        =   10
            Top             =   1560
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtMaxHour 
            Height          =   315
            Left            =   8520
            TabIndex        =   8
            Top             =   1200
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.CommandButton cmdGroup_Rent 
            Caption         =   "..."
            Height          =   300
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   780
            Width           =   315
         End
         Begin VB.CommandButton cmdEng_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   420
            Width           =   315
         End
         Begin VB.CheckBox chkActive 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   285
            Left            =   2400
            TabIndex        =   15
            Top             =   4560
            Width           =   825
         End
         Begin EMS.SmartTextBox txtEng_id 
            Height          =   315
            Left            =   2400
            TabIndex        =   1
            Top             =   420
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtRent_group 
            Height          =   315
            Left            =   2400
            TabIndex        =   3
            Top             =   780
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtEng_name 
            Height          =   315
            Left            =   3480
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   420
            Width           =   6195
            _ExtentX        =   10927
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2400
            TabIndex        =   14
            Top             =   4200
            Width           =   7275
            _ExtentX        =   12832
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
         Begin EMS.SmartTextBox txtHour_Low 
            Height          =   315
            Left            =   5880
            TabIndex        =   7
            Top             =   1200
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtDetail 
            Height          =   315
            Left            =   3480
            TabIndex        =   5
            Top             =   780
            Width           =   6195
            _ExtentX        =   10927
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
         Begin EMS.SmartTextBox txtHour_Standard 
            Height          =   315
            Left            =   2400
            TabIndex        =   6
            Top             =   1200
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   1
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
         Begin VB.Label Label12 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            Height          =   255
            Left            =   9120
            TabIndex        =   56
            Top             =   1560
            Width           =   495
         End
         Begin VB.Label lblMonthRateStep 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ช่วงการปรับอัตราค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   6840
            TabIndex        =   55
            Top             =   1560
            Width           =   1695
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งพนักงานขับ/ควบคุม"
            Height          =   255
            Left            =   240
            TabIndex        =   53
            Top             =   2040
            Width           =   2055
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปี"
            Height          =   255
            Left            =   6480
            TabIndex        =   52
            Top             =   1560
            Width           =   255
         End
         Begin VB.Label lblEcoLifeDoh 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อายุการใช้งานกรมบัญชีกลาง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   3720
            TabIndex        =   51
            Top             =   1560
            Width           =   2055
         End
         Begin VB.Label Label3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปี"
            Height          =   255
            Left            =   3120
            TabIndex        =   50
            Top             =   1560
            Width           =   255
         End
         Begin VB.Label lblEcoLifeMof 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "อายุการใช้งานกรมทางหลวง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   240
            TabIndex        =   49
            Top             =   1560
            Width           =   2055
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั่วโมง"
            Height          =   255
            Left            =   9120
            TabIndex        =   48
            Top             =   1200
            Width           =   615
         End
         Begin VB.Label lblMaxHour 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั่วโมงขั้นสูงสุด"
            Height          =   255
            Left            =   7350
            TabIndex        =   47
            Top             =   1200
            Width           =   1095
         End
         Begin VB.Label lblStdTime 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เวลามาตราฐาน"
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   1200
            TabIndex        =   46
            Top             =   1200
            Width           =   1095
         End
         Begin VB.Label Label11 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั่วโมง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3120
            TabIndex        =   45
            Top             =   1200
            Width           =   675
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั่วโมง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6480
            TabIndex        =   44
            Top             =   1200
            Width           =   495
         End
         Begin VB.Label lblMinHour 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั่วโมงขั้นต่ำ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4920
            TabIndex        =   43
            Top             =   1200
            Width           =   855
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   1560
            TabIndex        =   42
            Top             =   4200
            Width           =   735
         End
         Begin VB.Label lblRentGroup 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1080
            TabIndex        =   41
            Top             =   780
            Width           =   1275
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1080
            TabIndex        =   40
            Top             =   420
            Width           =   1275
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1560
            TabIndex        =   39
            Top             =   4560
            Width           =   735
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   300
         TabIndex        =   34
         Top             =   6270
         Width           =   11115
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3420
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
            Left            =   6120
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   0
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9180
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Index           =   0
            Left            =   60
            TabIndex        =   38
            Top             =   0
            Width           =   555
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2520
            TabIndex        =   37
            Top             =   0
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8220
            TabIndex        =   36
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5400
            TabIndex        =   35
            Top             =   0
            Width           =   735
         End
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   525
      Left            =   4800
      TabIndex        =   31
      Top             =   6570
      Width           =   4155
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   22
         Top             =   150
         Width           =   2535
         _ExtentX        =   4471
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
         TabIndex        =   21
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   3720
         TabIndex        =   23
         Top             =   120
         Width           =   375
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
End
Attribute VB_Name = "frmEMSS237"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS237"
Private Const SCREEN_ID = "EMSS237"
Private Const TITLE_NAME = "ข้อมูลกลุ่มเครื่องจักรกล"
Private iMode As Enum_ScrMode
Private mArray As CgrdArray
Private mGridEX As CGridEX
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private bFromLoad As Boolean
Private mRant_Type() As String

Private mArrayDataInGrid As CgrdArray

Private mPrintFromEQ As String
Private mPrintToEQ As String
Private mPrintGROUP_CODE As String
Private mFromName As String

Private mDrvPosCode As String
Private mDrvPosName As String

Private Const CONST_COL_COUNT = 2

Private Const CONST_DRV_POS_CODE = 0
Private Const CONST_DRV_POS_NAME = 1

Private m_CancelIGrid As Boolean

Public Property Get SelectCancelInGrid() As Boolean
   SelectCancelInGrid = m_CancelIGrid
End Property

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long


   Call Grid_Init_Default(GridEX1, False, True, True)
   
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสตำแหน่งพนักงานขับ/ควบคุม", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่งพนักงานขับ/ควบคุม", 5, jgexAlignLeft)
   
   m_TotalWidth = 10
      
   
   Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
   
   
   Call mArray.init(CONST_COL_COUNT)
   
   Call mGridEX.InitObject(GridEX1, mArray, , False)
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   GridEX1.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind

   iMode = Add
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   
   txtRent_group.Enabled = True
   txtDetail.Enabled = True
   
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

   If iMode = Add Then
      Call ClearField
      iMode = Initial
      txtRent_group.Enabled = False
   Else 'case Edit ต้อง load Data ใหม่
      iMode = Ready
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      txtRent_group.Enabled = True
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   txtDetail.Enabled = False
   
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

Private Sub cmdDelDrivePosition_Click()
On Error GoTo ErrHandle

Dim sRow As Long
Dim sDetail As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'If GridEX1.ItemCount = 0 Then GoTo BEFORE_EXIT
   If GridEX1.ItemCount = 0 Then
      Exit Sub
   End If
   sRow = GridEX1.row
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดพนักงานขับ/ควบคุม"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If GridEX1.Enabled Then GridEX1.SetFocus
      Exit Sub
   End If


   mArray.Remove GridEX1.RowIndex(GridEX1.row)
   mGridEX.Rebind
   
   If GridEX1.ItemCount = 0 Then
      cmdAddDrivePosition.Enabled = True
      cmdDelDrivePosition.Enabled = False
   End If
   
   GridEX1.row = sRow
   
mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDrivePosition_Click")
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

   If Not MycmdDelete_Click Then mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus: GoTo BEFORE_EXIT
   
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
Private Function MycmdDelete_Click() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String
'
   MycmdDelete_Click = False

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = Initial
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   Call ClearField
   mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      
   MycmdDelete_Click = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

Dim sEQ_TYPE_CODE As String
Dim sRENT_GROUP_CODE As String

   DeleteData = False

   pSASD = gSASc.SASDAlloc
   
   sEQ_TYPE_CODE = Trim$(txtEng_id.Text)
   sRENT_GROUP_CODE = Trim$(txtRent_group.Text)

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "CENTER_FLAG", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_DelRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, , pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub cmdAddDrivePosition_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call GetDataInGrid
   Call LstRateDrivePosition_Click

   GridEX1.row = mArray.ItemCount
   
   If mArray.ItemCount = 0 Then
      cmdDelDrivePosition.Enabled = False
   Else
      cmdDelDrivePosition.Enabled = True
   End If
   
mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDrivePosition_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetDataInGrid() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   GetDataInGrid = False
   m_CancelIGrid = True
   
   mArrayDataInGrid.Clear
   ReDim mData(CONST_COL_COUNT - 1) As String
   
   If mArray.ItemCount <> 0 Then
      
      For i = 1 To mArray.ItemCount
         mData(CONST_DRV_POS_CODE) = mArray.data(i, CONST_DRV_POS_CODE)
         mData(CONST_DRV_POS_NAME) = mArray.data(i, CONST_DRV_POS_NAME)
         mArrayDataInGrid.Add (mData)
      Next i
      
      m_CancelIGrid = False
   Else
      
   End If

   GetDataInGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "GetDataInGrid", gErrhandler.LastErrMsg
End Function



Private Function LstRateDrivePosition_Click() As Boolean
On Error GoTo ErrHandle
Dim Frm As frmEMSS291
Dim data(CONST_COL_COUNT) As String
Dim i As Long

   Set Frm = New frmEMSS291
   Set Frm.gARRAY_DATA_IN_GRID = mArrayDataInGrid
   Load Frm
   
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mArray.Clear
      
      'For i = 0 To pArray.ItemCount - 1
      For i = 0 To Frm.gARRAY_RENT_GROUP_DRIVE.ItemCount - 1
         data(CONST_DRV_POS_CODE) = Frm.gARRAY_RENT_GROUP_DRIVE(i + 1, 2)
         data(CONST_DRV_POS_NAME) = Frm.gARRAY_RENT_GROUP_DRIVE(i + 1, 3)
         mArray.Add data
      Next i
      
      mGridEX.Rebind
   
   End If

   Unload Frm

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstRateDrivePosition_Click")
   Err.Raise gErrhandler.LastErrNo, "LstRateDrivePosition_Click", gErrhandler.LastErrMsg
End Function


'Private Sub Grid_Add()
'On Error GoTo ErrHandle
'Dim pData() As String
'
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   pData(CONST_DRV_POS_CODE) = mDrvPosCode
'   pData(CONST_DRV_POS_NAME) = mDrvPosName
'
'   mArray.Add pData
'   mGridEX.Rebind
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Grid_Add")
'   Err.Raise gErrhandler.LastErrNo, "Grid_Add", gErrhandler.LastErrMsg
'End Sub


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = edit
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   
   txtRent_group.Enabled = True
   txtDetail.Enabled = True
   
   If mArray.ItemCount = 0 Then
      cmdDelDrivePosition.Enabled = False
   Else
      cmdDelDrivePosition.Enabled = True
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
Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set Frm = New frmEMSS129
   Load Frm
   If Not Frm.LoadFormCancel Then
      Frm.show vbModal
      If Not Frm.SelectCancel Then
         txtEng_id.Text = Frm.gId
         txtEng_name.Text = Frm.gDesc
         txtRent_group.Text = ""
         txtDetail.Text = ""
      End If
   End If
   mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
   Unload Frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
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
Private Sub cmdGroup_rent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MycmdSearch_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGroup_Rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS228
Dim sData As String
   
   If Not ValidateEng_id Then GoTo BEFORE_EXIT
   Set Frm = New frmEMSS228
   Frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   Load Frm
   If Not Frm.LoadFormCancel Then
      Frm.show vbModal
      If Not Frm.SelectCancel Then
         txtRent_group.Text = Frm.RENT_GROUP_CODE
         txtDetail.Text = Frm.RENT_GROUP_NAME
         If Not ValidateRent_Group Then Call ClearField_NonClear_Rentgroup: GoTo BEFORE_EXIT
         iMode = Ready
         Call SetButton(iMode)
         Call SetMode(Me, iMode)
         If GridEX1.ItemCount > 0 Then
            cmdPrint1.Enabled = cBoolTag(cmdPrint1.tag)
         Else
            cmdPrint1.Enabled = False
         End If
      End If
   End If
   mLock.UnlockUI: If txtRent_group.Enabled Then txtRent_group.SetFocus
   Unload Frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint1_Click()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS237p.FROM_NAME = SCREEN_ID
   frmEMSS237p.show vbModal
   
   If frmEMSS237p.SelectPrint Then
      mPrintFromEQ = frmEMSS237p.FromEQ
      mPrintToEQ = frmEMSS237p.ToEQ
      mPrintGROUP_CODE = frmEMSS237p.GROUP_CODE

      Unload frmEMSS237p
      
      If Not PrintReport(errcode) Then GoTo BEFORE_EXIT
      
   Else
      Unload frmEMSS237p
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As Object
Dim pVSP As SVSP
Dim pSuccess As Boolean
   PrintReport = False
   Load frmPreview
   Set clsReport = New clsRptEMSM237
   Set pVSP = frmPreview.mSVSP
   clsReport.LET_VSP = pVSP
   clsReport.FROM_EQ = mPrintFromEQ
   clsReport.TO_EQ = mPrintToEQ
   clsReport.GROUP_CODE = mPrintGROUP_CODE
   
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   pSuccess = clsReport.PrintReport
   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function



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
Private Function MycmdSave_Click() As Boolean
On Error GoTo ErrHandle

   MycmdSave_Click = False

   If GridEX1.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, Label10.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdAddDrivePosition.Enabled Then cmdAddDrivePosition.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
         mArray.Clear
         mGridEX.Rebind
   End If
   If iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
         mArray.Clear
         mGridEX.Rebind
   End If
   
   
   
   If Not ValidateRent_Group Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

   MycmdSave_Click = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSave_Click", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pTmpMonthRateStep As Long

   ValidateData = False
   
   If Not ValidateEng_id Then GoTo BEFORE_EXIT
   
   If Trim$(txtRent_group.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRent_group.Enabled Then txtRent_group.SetFocus
      GoTo BEFORE_EXIT
   End If


   If Not IsNumeric(txtRent_group.Text) Or Len(Trim$(txtRent_group.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRent_group.Enabled Then txtRent_group.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDetail.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียด" & lblRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDetail.Enabled Then txtDetail.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim(txtHour_Standard.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblStdTime.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtHour_Standard.Enabled Then txtHour_Standard.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(txtHour_Standard.Text) > (24 * 365) Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblStdTime.Caption & " ต้องมีค่าน้อยกว่า " & (24 * 365) & " ชั่วโมง ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtHour_Standard.Enabled Then txtHour_Standard.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(txtHour_Low.Text) > 24 Then
      Call GetResMsg(0, lblMinHour.Caption & " ต้องมีค่าน้อยกว่า 24 ชั่วโมง ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtHour_Low.Enabled Then txtHour_Low.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(txtMaxHour.Text) > 24 Then
      Call GetResMsg(0, lblMaxHour.Caption & " ต้องมีค่าน้อยกว่า 24 ชั่วโมง ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtMaxHour.Enabled Then txtMaxHour.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(txtHour_Low.Text) > val(txtMaxHour.Text) Then
      Call GetResMsg(0, lblMinHour.Caption & " ต้องมีค่าน้อยกว่า" & lblMaxHour.Caption, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtHour_Low.Enabled Then txtHour_Low.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim(txtEcoLifeDoh.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEcoLifeDoh.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEcoLifeDoh.Enabled Then txtEcoLifeDoh.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim(txtEcoLifeMof.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEcoLifeMof.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEcoLifeMof.Enabled Then txtEcoLifeMof.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim(txtMonthRateStep.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMonthRateStep.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtMonthRateStep.Enabled Then txtMonthRateStep.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   pTmpMonthRateStep = val(Trim(txtMonthRateStep.Text))
   If pTmpMonthRateStep = 0 Or pTmpMonthRateStep < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblMonthRateStep.Caption, "ข้อมูลต้องอยู่ระหว่าง 1 - 36 โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtMonthRateStep.Enabled Then txtMonthRateStep.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If pTmpMonthRateStep > 36 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblMonthRateStep.Caption, "ข้อมูลต้องอยู่ระหว่าง 1 - 36 โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtMonthRateStep.Enabled Then txtMonthRateStep.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdSearch_Click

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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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

'Private Sub SelectFile()
'On Error GoTo ErrHandle
'Dim PathName As String
'
'   cmdDialog.FileName = ""
'   cmdDialog.DialogTitle = "ระบุชื่อ File"
'   cmdDialog.InitDir = gAppPathReport
'   cmdDialog.DefaultExt = "txt"
'   cmdDialog.Flags = cdlOFNOverwritePrompt
'   cmdDialog.Filter = "Text (*.txt)|*.txt"
'   cmdDialog.FilterIndex = 1
'   cmdDialog.ShowSave
'   PathName = cmdDialog.FileName
'
'   If PathName = "" Then
'      txtToFile.Text = ""
'      chkToFile.value = Unchecked
'      'cmdToFile.Enabled = False
'      GoTo BEFORE_EXIT
'   Else
'      txtToFile.Text = PathName
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
'   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
'End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   CmdDialog.FileName = ""
   CmdDialog.DialogTitle = "ระบุชื่อ File"
   CmdDialog.InitDir = gAppPathReport
   CmdDialog.DefaultExt = "txt"
   CmdDialog.Flags = cdlOFNOverwritePrompt
   CmdDialog.Filter = FilterPic
   CmdDialog.FilterIndex = 1
   CmdDialog.ShowSave
   PathName = CmdDialog.FileName

   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      txtToFile.Locked = True
      cmdToFile.Enabled = True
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





Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   If bFromLoad Then
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      bFromLoad = False
   End If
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
   'Set mArrayRentGroupDrive = New CgrdArray
   'Call mArrayRentGroupDrive.Init(CONST_COL_COUNT)
   Set mArrayDataInGrid = New CgrdArray
   Call mArrayDataInGrid.init(CONST_COL_COUNT)
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdGroup_Rent.tag = "SEARCH"
   cmdEng_id.tag = "SEARCH"
   cmdGroup_Rent.tag = "SEARCH"
   cmdPrint1.tag = "PRINT"
   Call InitForm_Style(Me, True, True)

   Call InitGrid

   iMode = Initial
   bFromLoad = True
   cmdAddDrivePosition.Enabled = False
   cmdDelDrivePosition.Enabled = False
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   txtRent_group.Enabled = False
   txtDetail.Enabled = False
   'Call SetCombo
   
   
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
'Private Sub SetCombo()
'On Error GoTo ErrHandle
'
'   If Not LoadDataCbo_RentType(cboType_Rent, mRant_Type()) Then GoTo BEFORE_EXIT
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
'   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
'End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

      cmdCancel.Left = 10320
      cmdSave.Left = 8940
               
      Select Case p_iActMode
      
         Case Initial
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Then
                  obj.ForeColor = &H0&
                  If obj.Name = txtEng_id.Name Or obj.Name = txtRent_group.Name Then
                     obj.Locked = False
                  Else
                     If obj.Name = txtHour_Standard.Name Or obj.Name = txtHour_Low.Name _
                     Or obj.Name = txtMaxHour.Name Or obj.Name = txtEcoLifeMof.Name _
                     Or obj.Name = txtEcoLifeDoh.Name Or obj.Name = txtRemark.Name _
                     Or obj.Name = txtMonthRateStep.Name Then
                        obj.Locked = True
                     End If
                  End If
               End If
               If (TypeOf obj Is CheckBox) Then
                  obj.value = 0
                  obj.Enabled = False
               End If
               If (TypeOf obj Is ComboBox) Then
                  obj.listindex = -1
                  obj.Text = ""
                  obj.Enabled = False
               End If
            Next obj
            cmdAddDrivePosition.Enabled = False
            cmdDelDrivePosition.Enabled = False
            cmdGroup_Rent.Enabled = cBoolTag(cmdGroup_Rent.tag)
            

            cmdPrint1.Enabled = cBoolTag(cmdPrint1.tag)
            cmdEng_id.Enabled = cBoolTag(cmdEng_id.tag)
            
            fraToFile.Visible = True
         
            fraToFile.Enabled = True
            chkToFile.Enabled = True
            txtToFile.Enabled = True
            cmdToFile.Enabled = True
         Case Add
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Then
                  obj.ForeColor = &H0&
                  obj.Text = ""
                  If obj.Name = txtEng_id.Name Or obj.Name = txtRent_group.Name Then
                     obj.Locked = False
                  Else
                     If obj.Name = txtHour_Standard.Name Or obj.Name = txtHour_Low.Name _
                     Or obj.Name = txtMaxHour.Name Or obj.Name = txtEcoLifeMof.Name _
                     Or obj.Name = txtEcoLifeDoh.Name Or obj.Name = txtRemark.Name _
                     Or obj.Name = txtMonthRateStep.Name Then
                        obj.Locked = False
                     End If
                     txtDetail.Enabled = True
                  End If
               End If
               If (TypeOf obj Is CheckBox) Then
                   obj.value = 1
                   obj.Enabled = True
               End If
               If (TypeOf obj Is ComboBox) Then
                  obj.listindex = -1
                  obj.Text = ""
                  obj.Enabled = True
               End If
            Next obj
            
            cmdAddDrivePosition.Enabled = True
            If GridEX1.ItemCount = 0 Then
               cmdDelDrivePosition.Enabled = False
            Else
               cmdDelDrivePosition.Enabled = True
            End If
            
            cmdGroup_Rent.Enabled = False
            cmdEng_id.Enabled = cBoolTag(cmdEng_id.tag)
            mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
            cmdPrint1.Enabled = False
            
            fraToFile.Visible = False
         
            fraToFile.Enabled = True
            chkToFile.Enabled = True
            txtToFile.Enabled = True
            cmdToFile.Enabled = True
         Case edit
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Then
                  obj.ForeColor = &H0&
                  If obj.Name = txtEng_id.Name Or obj.Name = txtRent_group.Name Then
                     obj.Locked = True
                  Else
                     If obj.Name = txtHour_Standard.Name Or obj.Name = txtHour_Low.Name _
                     Or obj.Name = txtMaxHour.Name Or obj.Name = txtEcoLifeMof.Name _
                     Or obj.Name = txtEcoLifeDoh.Name Or obj.Name = txtRemark.Name _
                     Or obj.Name = txtMonthRateStep.Name Then
                        obj.Locked = False
                     End If
                  End If
                  txtDetail.Enabled = True
               End If
               If (TypeOf obj Is ComboBox) Then
                  obj.Enabled = True
               End If
               If (TypeOf obj Is CheckBox) Then
                   'obj.Value = 1
                   obj.Enabled = True
               End If
            Next obj
            cmdAddDrivePosition.Enabled = True
            If GridEX1.ItemCount = 0 Then
               cmdDelDrivePosition.Enabled = False
            Else
               cmdDelDrivePosition.Enabled = True
            End If
            cmdGroup_Rent.Enabled = False
            cmdEng_id.Enabled = False
            mLock.UnlockUI: If txtHour_Standard.Enabled Then txtHour_Standard.SetFocus
            cmdPrint1.Enabled = False
            
            fraToFile.Visible = False
         
            fraToFile.Enabled = True
            chkToFile.Enabled = True
            txtToFile.Enabled = True
            cmdToFile.Enabled = True
         Case Ready
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Then
                  obj.ForeColor = &H0&
                  If obj.Name = txtEng_id.Name Or obj.Name = txtRent_group.Name Then
                     obj.Locked = False
                  Else
                     If obj.Name = txtHour_Standard.Name Or obj.Name = txtHour_Low.Name _
                     Or obj.Name = txtMaxHour.Name Or obj.Name = txtEcoLifeMof.Name _
                     Or obj.Name = txtEcoLifeDoh.Name Or obj.Name = txtRemark.Name _
                     Or obj.Name = txtMonthRateStep.Name Then
                        obj.Locked = True
                        obj.ForeColor = &H808080
                     End If
                  End If
                  txtDetail.Enabled = False
               End If
               If (TypeOf obj Is CheckBox) Then
                   obj.Enabled = False
               End If
               If (TypeOf obj Is ComboBox) Then
                   obj.Enabled = False
               End If
            Next obj
            cmdAddDrivePosition.Enabled = False
            cmdDelDrivePosition.Enabled = False
            cmdGroup_Rent.Enabled = cBoolTag(cmdGroup_Rent.tag)
            cmdEng_id.Enabled = cBoolTag(cmdEng_id.tag)
            cmdPrint1.Enabled = cBoolTag(cmdPrint1.tag)
            
            fraToFile.Visible = True
         
            fraToFile.Enabled = True
            chkToFile.Enabled = True
            txtToFile.Enabled = True
            cmdToFile.Enabled = True
      End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
          obj.Text = ""
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.listindex = -1
         obj.Text = ""
      End If
      If (TypeOf obj Is CheckBox) Then
          obj.value = False
      End If
   Next obj
   
   mArray.Clear
   mGridEX.Rebind
   
   If Not bFromLoad Then mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_NonClear_Engid()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name <> txtEng_id.Name Then
            obj.Text = ""
         End If
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.listindex = -1
         obj.Text = ""
      End If
      If (TypeOf obj Is CheckBox) Then
          obj.value = False
      End If
   Next obj
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Engid")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Engid", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_NonClear_Rentgroup()
On Error GoTo ErrHandle
Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name <> txtEng_id.Name Then
            If obj.Name <> txtEng_name.Name Then
               If obj.Name <> txtRent_group.Name Then
                  obj.Text = ""
               End If
            End If
         End If
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.listindex = -1
         obj.Text = ""
      End If
      If (TypeOf obj Is CheckBox) Then
          obj.value = False
      End If
   Next obj
   If Not bFromLoad Then mLock.UnlockUI: If txtRent_group.Enabled Then txtRent_group.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Rentgroup")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Rentgroup", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS237 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtDetail_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDetail)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDetail_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_Change()
On Error GoTo ErrHandle

   If iMode = Add Or iMode = edit Then
      txtEng_name.Text = ""
   Else
      Call ClearField_NonClear_Engid
      iMode = Initial
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
   End If
   
   If Len(Trim$(txtEng_id.Text)) = 2 Then
      txtRent_group.Enabled = True
   Else
      txtRent_group.Enabled = False
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEng_id() As Boolean
On Error GoTo ErrHandle

   ValidateEng_id = False

   If txtEng_id.Locked = True Then ValidateEng_id = True: GoTo BEFORE_EXIT
   
   If Trim$(txtEng_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtEng_id.Text) Or Len(Trim$(txtEng_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblEqType.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Eng_id Then
      mLock.UnlockUI
      If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Eng_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadData_Eng_id = False
   
   sID = Trim$(txtEng_id.Text)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblEqType.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   txtEng_name.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadData_Eng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Eng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Eng_id", gErrhandler.LastErrMsg
End Function

Private Sub txtEng_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Not CheckKeyDown_Permission(cmdEng_id.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Trim$(txtEng_id.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateRent_Group() As Boolean
On Error GoTo ErrHandle

   ValidateRent_Group = False
   
   If Trim$(txtRent_group.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRent_group.Enabled Then txtRent_group.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtRent_group.Text) Or Len(Trim$(txtRent_group.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRent_group.Enabled Then txtRent_group.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataRent_id Then GoTo BEFORE_EXIT

   ValidateRent_Group = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataRent_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sEng_id As String
Dim sRent_group As String
Dim sStatus As String
Dim sOk As String
Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRent_id = False

   sEng_id = Trim$(txtEng_id.Text)
   sRent_group = Trim$(txtRent_group.Text)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data

   txtDetail.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME") 'รายละเอียด
   'cboType_Rent.Text = CheckcboRentType_intoText(gSASc.SASDGetValue(rcode, "RENT_TYPE_CODE"))  'ประเภทค่าเช่า
   txtDetail.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   txtHour_Standard.Text = gSASc.SASDGetValue(rcode, "STD_TIME")  'เวลาทำงานมาตรฐาน ชั่วโมง / ปี
   txtHour_Low.Text = gSASc.SASDGetValue(rcode, "MIN_HOUR")  'ชั่วโมงขั้นต่ำในการทำงานแต่ละวัน
   txtMaxHour.Text = gSASc.SASDGetValue(rcode, "MAX_HOUR")  'ชั่วโมงขั้นสูงสุดในการทำงานแต่ละวัน
   txtEcoLifeMof.Text = gSASc.SASDGetValue(rcode, "ECO_LIFE_MOF")  'ชั่วโมงอายุการใช้งานกรมทางหลวง
   txtEcoLifeDoh.Text = gSASc.SASDGetValue(rcode, "ECO_LIFE_DOH")  'ชั่วโมงอายุการใช้งานกรมบัญชีกลาง
   txtMonthRateStep.Text = gSASc.SASDGetValue(rcode, "MONTH_RATE_STEP")  'ช่วงการปรับอัตราค่าเช่า
   txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK") 'หมายเหตุ
   sStatus = gSASc.SASDGetValue(rcode, "STATUS")  'สถานะY = ใช้งานN = ยกเลิก
   If sStatus = gSTATUS_OK Then
      chkActive.value = 1
   Else
      chkActive.value = 0
   End If
   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")  'ผู้สร้าง
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))    'วันที่สร้าง
  
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")  'ผู้ปรับปรุง
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))  'วันที่ปรับปรุง
   
   
   
   '*********************************************************************************************
   
    'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then
        mArray.Clear
        mGridEX.Rebind
       GoTo BEFORE_EXIT
    End If

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   mArray.Clear
   mGridEX.Rebind

   For i = 1 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
       
      pData(CONST_DRV_POS_CODE) = pDataReturn(0)
      pData(CONST_DRV_POS_NAME) = pDataReturn(1)
  
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   
   '**********************************************************************************************
   
   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function
Private Sub txtHour_Low_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtHour_Low)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtHour_Low_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtHour_Standard_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtHour_Standard)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtHour_Standard_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
    Call SetHighLightTextBox(txtRemark)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRent_group_Change()
On Error GoTo ErrHandle

   If iMode = Add Then
   ElseIf iMode = edit Then
      Call ClearField_NonClear_Rentgroup
   Else
      iMode = Initial
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
      If Len(Trim$(txtEng_id.Text)) = 2 Then
         txtRent_group.Enabled = True
      Else
         txtRent_group.Enabled = False
      End If
      Call ClearField_NonClear_Rentgroup

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_group_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRent_group_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRent_group)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_group_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
'Private Function CheckcboRentType_intoText(ByRef sData As String, Optional isRequest As Boolean = True) As String
'On Error GoTo ErrHandle
'Dim i As Long
'
'   If cboType_Rent.ListCount = 0 Then GoTo BEFORE_EXIT
'
'   If isRequest Then
'      For i = 0 To UBound(mRant_Type)
'         If mRant_Type(i, 0) = sData Then
'            CheckcboRentType_intoText = mRant_Type(i, 1)
'            cboType_Rent.listindex = i
'            GoTo BEFORE_EXIT
'         End If
'      Next i
'      CheckcboRentType_intoText = sData
'      cboType_Rent.listindex = -1
'   Else
'      CheckcboRentType_intoText = mRant_Type(sData, 0)
'   End If
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CheckcboRentType_intoText")
'   Err.Raise gErrhandler.LastErrNo, "CheckcboRentType_intoText", gErrhandler.LastErrMsg
'End Function
Private Sub txtRent_group_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtRent_group.Text) = "" Then GoTo BEFORE_EXIT
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEng_id Then Call ClearField_NonClear_Engid:   GoTo BEFORE_EXIT
      If Not CheckKeyDown_Permission(cmdGroup_Rent.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not ValidateRent_Group Then Call ClearField_NonClear_Rentgroup:   GoTo BEFORE_EXIT
      iMode = Ready
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_group_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim sROWS As Long

Dim sEQ_TYPE_CODE As String: Dim sRENT_GROUP_CODE As String
Dim sRENT_GROUP_NAME As String: Dim sRENT_TYPE_CODE As String
Dim sSTD_TIME As String: Dim sMIN_HOUR As String
Dim sMAX_HOUR As String
Dim sECO_LIFE_MOF As String
Dim sECO_LIFE_DOH As String
Dim sMONTH_RATE_STEP As String
Dim sREMARK As String: Dim sStatus As String

Dim sDRV_POS_CODE As String

InsertData = False


   sEQ_TYPE_CODE = Trim$(txtEng_id.Text)
   sRENT_GROUP_CODE = Trim$(txtRent_group.Text)
   sRENT_GROUP_NAME = Trim$(txtDetail.Text)
   'sRENT_TYPE_CODE = CheckcboRentType_intoText(Trim$(cboType_Rent.listindex), False)
   sSTD_TIME = Trim$(txtHour_Standard.Text)
   sMIN_HOUR = Trim$(txtHour_Low.Text)
   sMAX_HOUR = Trim$(txtMaxHour.Text)
   sECO_LIFE_MOF = Trim$(txtEcoLifeMof.Text)
   sECO_LIFE_DOH = Trim$(txtEcoLifeDoh.Text)
   sMONTH_RATE_STEP = Trim$(txtMonthRateStep.Text)
   sREMARK = Trim$(txtRemark.Text)

   If chkActive.value = 1 Then
      sStatus = gSTATUS_OK
   Else
      sStatus = gSTATUS_CANCEL
   End If

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_NAME", sRENT_GROUP_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ECO_LIFE_MOF", sECO_LIFE_MOF) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ECO_LIFE_DOH", sECO_LIFE_DOH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MONTH_RATE_STEP", sMONTH_RATE_STEP) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE", sRENT_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Trim$(sSTD_TIME) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STD_TIME", sSTD_TIME) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sMIN_HOUR) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MIN_HOUR", sMIN_HOUR) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sMAX_HOUR) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MAX_HOUR", sMAX_HOUR) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sREMARK) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT

   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   
   '*****************************************************************************************
   sROWS = 0
   
   For i = 1 To mArray.ItemCount
      sDRV_POS_CODE = mArray.data(i, CONST_DRV_POS_CODE)
      If Not SASDAddVar_Array(gSASc, pSASD, "DRV_POS_CODE", sDRV_POS_CODE, sROWS) Then GoTo BEFORE_EXIT
      sROWS = sROWS + 1
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "DETAIL_COUNT", sROWS) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSASc, "E2_InsRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")

   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_TYPE_CODE") > 0 Then
         txtEng_id.SetFocus
      End If
      If InStr(pMsg, "RENT_GROUP_CODE") > 0 Then
         txtRent_group.SetFocus
      End If
      If InStr(pMsg, "sRENT_GROUP_NAME") > 0 Then
         txtDetail.SetFocus
      End If
   End If

   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Add_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

InsertData = True

BEFORE_EXIT:
   Call gSASc.SASDFree(pSASD)
   Exit Function
ErrHandle:
   Call gSASc.SASDFree(pSASD)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim sROWS As Long

Dim sEQ_TYPE_CODE As String: Dim sRENT_GROUP_CODE As String
Dim sRENT_GROUP_NAME As String: Dim sRENT_TYPE_CODE As String
Dim sSTD_TIME As String
Dim sMIN_HOUR As String
Dim sMAX_HOUR As String
Dim sECO_LIFE_MOF As String
Dim sECO_LIFE_DOH As String
Dim sMONTH_RATE_STEP As String
Dim sREMARK As String
Dim sStatus As String

Dim sDRV_POS_CODE As String

UpdateData = False

   sEQ_TYPE_CODE = Trim$(txtEng_id.Text)
   sRENT_GROUP_CODE = Trim$(txtRent_group.Text)
   sRENT_GROUP_NAME = Trim$(txtDetail.Text)
  ' sRENT_TYPE_CODE = CheckcboRentType_intoText(Trim$(cboType_Rent.listindex), False)
   sSTD_TIME = Trim$(txtHour_Standard.Text)
   sMIN_HOUR = Trim$(txtHour_Low.Text)
   sMAX_HOUR = Trim$(txtMaxHour.Text)
   sECO_LIFE_MOF = Trim$(txtEcoLifeMof.Text)
   sECO_LIFE_DOH = Trim$(txtEcoLifeDoh.Text)
   sMONTH_RATE_STEP = Trim$(txtMonthRateStep.Text)
   sREMARK = Trim$(txtRemark.Text)

   If chkActive.value = 1 Then
      sStatus = gSTATUS_OK
   Else
      sStatus = gSTATUS_CANCEL
   End If

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_NAME", sRENT_GROUP_NAME) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE", sRENT_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ECO_LIFE_MOF", sECO_LIFE_MOF) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ECO_LIFE_DOH", sECO_LIFE_DOH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MONTH_RATE_STEP", sMONTH_RATE_STEP) Then GoTo BEFORE_EXIT
   If Trim$(sSTD_TIME) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STD_TIME", sSTD_TIME) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sMIN_HOUR) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MIN_HOUR", sMIN_HOUR) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sMAX_HOUR) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MAX_HOUR", sMAX_HOUR) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sREMARK) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   
   
   
   
   '*****************************************************************************************
   sROWS = 0
   
   For i = 1 To mArray.ItemCount
      sDRV_POS_CODE = mArray.data(i, CONST_DRV_POS_CODE)
      If Not SASDAddVar_Array(gSASc, pSASD, "DRV_POS_CODE", sDRV_POS_CODE, sROWS) Then GoTo BEFORE_EXIT
      sROWS = sROWS + 1
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "DETAIL_COUNT", sROWS) Then GoTo BEFORE_EXIT
   
   
   
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_UpdRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")

   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_TYPE_CODE") > 0 Then
         txtEng_id.SetFocus
      End If
      If InStr(pMsg, "RENT_GROUP_CODE") > 0 Then
         txtRent_group.SetFocus
      End If
      If InStr(pMsg, "sRENT_GROUP_NAME") > 0 Then
         txtDetail.SetFocus
      End If
   End If
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
UpdateData = True

BEFORE_EXIT:
   Call gSASc.SASDFree(pSASD)
   Exit Function
ErrHandle:
   Call gSASc.SASDFree(pSASD)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
