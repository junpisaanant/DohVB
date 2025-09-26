VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS352b 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แก้ไขรายการตัดจ่ายน้ำมัน"
   ClientHeight    =   7050
   ClientLeft      =   2640
   ClientTop       =   2820
   ClientWidth     =   7080
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   7080
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   5880
      TabIndex        =   45
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   1095
      Left            =   60
      TabIndex        =   23
      Top             =   0
      Width           =   6915
      Begin VB.OptionButton optNew 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เบิกใหม่"
         Enabled         =   0   'False
         Height          =   255
         Left            =   1800
         TabIndex        =   37
         Top             =   420
         Width           =   975
      End
      Begin VB.OptionButton optRemain 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยกมา"
         Enabled         =   0   'False
         Height          =   255
         Left            =   1020
         TabIndex        =   36
         Top             =   420
         Value           =   -1  'True
         Width           =   795
      End
      Begin EMS.SmartTextBox txtP608 
         Height          =   315
         Left            =   5220
         TabIndex        =   24
         Top             =   60
         Width           =   1275
         _ExtentX        =   2249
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
         Text            =   "4100001"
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
      Begin EMS.SmartTextBox txtFrom 
         Height          =   315
         Left            =   1620
         TabIndex        =   25
         Top             =   60
         Width           =   1935
         _ExtentX        =   3413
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
         Text            =   "FORD TYPE M2C-33G"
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
         Left            =   5220
         TabIndex        =   26
         Top             =   780
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtOilType 
         Height          =   315
         Left            =   1020
         TabIndex        =   32
         Top             =   60
         Width           =   555
         _ExtentX        =   979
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
         Text            =   "OIL10"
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
         Left            =   5220
         TabIndex        =   35
         Top             =   420
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14936298
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPrice 
         Height          =   315
         Left            =   1020
         TabIndex        =   38
         Top             =   780
         Width           =   855
         _ExtentX        =   1508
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
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วย"
         Height          =   195
         Left            =   6300
         TabIndex        =   41
         Top             =   780
         Width           =   435
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "(บาท)"
         Height          =   255
         Left            =   1920
         TabIndex        =   40
         Top             =   780
         Width           =   615
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคา"
         Height          =   255
         Left            =   480
         TabIndex        =   39
         Top             =   780
         Width           =   435
      End
      Begin VB.Label lblFrom 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดน้ำมัน"
         Height          =   255
         Left            =   60
         TabIndex        =   31
         Top             =   60
         Width           =   915
      End
      Begin VB.Label lblTo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภท"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   300
         TabIndex        =   30
         Top             =   420
         Width           =   675
      End
      Begin VB.Label lblP608 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิง พ.6-07/พ.1-04"
         Height          =   255
         Left            =   3660
         TabIndex        =   29
         Top             =   60
         Width           =   1515
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   255
         Left            =   4560
         TabIndex        =   28
         Top             =   420
         Width           =   615
      End
      Begin VB.Label lblMan1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวน"
         Height          =   195
         Left            =   4320
         TabIndex        =   27
         Top             =   780
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายการตัดจ่าย"
      Height          =   4695
      Left            =   60
      TabIndex        =   5
      Top             =   1140
      Width           =   6915
      Begin GridEX20.GridEX GridEX1 
         Height          =   2535
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   6555
         _ExtentX        =   11562
         _ExtentY        =   4471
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
         ColumnsCount    =   4
         Column(1)       =   "frmEMSS352b.frx":0000
         Column(2)       =   "frmEMSS352b.frx":014C
         Column(3)       =   "frmEMSS352b.frx":0268
         Column(4)       =   "frmEMSS352b.frx":037C
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS352b.frx":0474
         FormatStyle(2)  =   "frmEMSS352b.frx":0554
         FormatStyle(3)  =   "frmEMSS352b.frx":06B0
         FormatStyle(4)  =   "frmEMSS352b.frx":0760
         FormatStyle(5)  =   "frmEMSS352b.frx":0814
         FormatStyle(6)  =   "frmEMSS352b.frx":08EC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS352b.frx":09A4
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1335
         Left            =   120
         TabIndex        =   15
         Top             =   3240
         Width           =   6675
         Begin VB.CommandButton cmdMachineBrandID 
            Caption         =   "..."
            Height          =   300
            Left            =   3300
            TabIndex        =   33
            Top             =   240
            Width           =   300
         End
         Begin VB.CommandButton cmdAddOrder 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   3180
            TabIndex        =   18
            Top             =   960
            Width           =   1100
         End
         Begin VB.CommandButton cmdEditOrder 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   4320
            TabIndex        =   17
            Top             =   960
            Width           =   1100
         End
         Begin VB.CommandButton cmdDeleteOrder 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   5460
            TabIndex        =   16
            Top             =   960
            Width           =   1100
         End
         Begin EMS.SmartTextBox txtMeterWhenService 
            Height          =   315
            Left            =   1680
            TabIndex        =   19
            Top             =   600
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   7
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
         Begin EMS.SmartTextBox txtMacID 
            Height          =   315
            Left            =   4980
            TabIndex        =   20
            Top             =   600
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtMachineBrandID 
            Height          =   315
            Left            =   1680
            TabIndex        =   42
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   7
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
            Index           =   1
            Left            =   4980
            TabIndex        =   48
            Top             =   240
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14936298
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วย"
            Height          =   255
            Left            =   2520
            TabIndex        =   44
            Top             =   600
            Width           =   675
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบสั่งจ่ายน้ำมัน"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Left            =   180
            TabIndex        =   43
            Top             =   240
            Width           =   1455
         End
         Begin VB.Label lblMachineID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3240
            TabIndex        =   34
            Top             =   600
            Width           =   1605
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Left            =   4020
            TabIndex        =   22
            Top             =   240
            Width           =   915
         End
         Begin VB.Label lblMeterWhenService 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   960
            TabIndex        =   21
            Top             =   600
            Width           =   675
         End
      End
      Begin EMS.SmartTextBox txtRemain 
         Height          =   315
         Left            =   5100
         TabIndex        =   46
         Top             =   2880
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         Alignment       =   2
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
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "คงเหลือ"
         Height          =   195
         Left            =   4200
         TabIndex        =   47
         Top             =   2880
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   5880
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   60
      TabIndex        =   3
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1200
      TabIndex        =   2
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2340
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   4740
      TabIndex        =   0
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   5340
      TabIndex        =   7
      Top             =   6240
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
      Text            =   "01/10/2546 08:30:00"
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
      Left            =   840
      TabIndex        =   8
      Top             =   6240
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
      Text            =   "LOGIN_NAME"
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
      Left            =   5340
      TabIndex        =   9
      Top             =   5880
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
      Text            =   "01/10/2546 08:30:00"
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
      Left            =   840
      TabIndex        =   10
      Top             =   5880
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
      Text            =   "LOGIN_NAME"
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
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   255
      Left            =   300
      TabIndex        =   14
      Top             =   5880
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   255
      Left            =   4560
      TabIndex        =   13
      Top             =   5880
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   255
      Left            =   4320
      TabIndex        =   12
      Top             =   6240
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   255
      Left            =   60
      TabIndex        =   11
      Top             =   6240
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS352b"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMode As Enum_ScrMode
Private mRecordCount As Long

Private Const MODULE_NAME = "frmEMSS352b"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ใบสั่งการบริการหล่อลื่น"

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, ""), vbDefaultButton2 + vbYesNo + vbQuestion) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)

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

Private Sub cmdMachineBrandID_Click()
On Error GoTo ErrHandle

   frmEMSS352c.show vbModal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineBrandID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSD123_Click()
On Error GoTo ErrHandle

   Call Openform_Child(frmEMSS332, , True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSD123_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   mMode = Add
   Call SetMode(Me, mMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   mMode = Edit
   Call SetMode(Me, mMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)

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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Call InitForm_Style(Me)

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"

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

   Set mLock = New clsLockUI
   Set frmEMSS352b = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
