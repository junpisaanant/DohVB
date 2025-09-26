VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS155 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7995
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9030
      TabIndex        =   20
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelReg 
      Caption         =   "ยกเลิกปรับปรุงการต่ออายุภาษี"
      Height          =   375
      Left            =   6780
      TabIndex        =   19
      Top             =   6720
      Width           =   2415
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4080
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprReg 
      Caption         =   "ปรับปรุงการต่ออายุภาษี"
      Height          =   375
      Left            =   6780
      TabIndex        =   18
      Top             =   6720
      Width           =   2205
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5430
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5460
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   210
         Width           =   315
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   135
         TabIndex        =   36
         Top             =   6120
         Width           =   11490
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   37
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   38
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6480
            TabIndex        =   39
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   40
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   0
            TabIndex        =   44
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   43
            Top             =   120
            Width           =   735
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5760
            TabIndex        =   42
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   41
            Top             =   120
            Width           =   885
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   2130
         Left            =   120
         TabIndex        =   26
         Top             =   3990
         Width           =   11535
         Begin VB.Frame Frame4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดเครื่องจักรกล"
            Height          =   1845
            Left            =   4320
            TabIndex        =   28
            Top             =   180
            Width           =   5610
            Begin EMS.SmartTextBox txtORG_Name_Owner 
               Height          =   315
               Left            =   2625
               TabIndex        =   33
               Top             =   450
               Width           =   2790
               _ExtentX        =   4921
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin EMS.SmartTextBox txtORG_Code_Renter 
               Height          =   315
               Left            =   2010
               TabIndex        =   29
               TabStop         =   0   'False
               Top             =   810
               Width           =   585
               _ExtentX        =   1032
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
            Begin EMS.SmartTextBox txtORG_Name_Renter 
               Height          =   315
               Left            =   2625
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   810
               Width           =   2790
               _ExtentX        =   4921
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
            Begin EMS.SmartTextBox txtORG_Code_Owner 
               Height          =   315
               Left            =   2010
               TabIndex        =   34
               TabStop         =   0   'False
               Top             =   450
               Width           =   585
               _ExtentX        =   1032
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
            Begin EMS.SmartTextBox txtEQ_Status_Name 
               Height          =   315
               Left            =   2310
               TabIndex        =   47
               TabStop         =   0   'False
               Top             =   1170
               Width           =   3105
               _ExtentX        =   5477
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
            Begin EMS.SmartTextBox txtEQ_Status_Code 
               Height          =   315
               Left            =   2010
               TabIndex        =   46
               TabStop         =   0   'False
               Top             =   1170
               Width           =   270
               _ExtentX        =   476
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
            Begin VB.Label lblORG_Renter 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "ศูนย์เครื่องจักรกลผู้ให้เช่า"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   135
               TabIndex        =   45
               Top             =   810
               Width           =   1815
            End
            Begin VB.Label lblORG_Owner 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   90
               TabIndex        =   32
               Top             =   450
               Width           =   1860
            End
            Begin VB.Label lblEQ_Status 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "สถานะเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   540
               TabIndex        =   31
               Top             =   1170
               Width           =   1380
            End
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "การต่ออายุภาษี"
            Height          =   1845
            Left            =   135
            TabIndex        =   27
            Top             =   180
            Width           =   4065
            Begin VB.CommandButton cmdDOH 
               Caption         =   "..."
               Height          =   300
               Left            =   3270
               TabIndex        =   3
               TabStop         =   0   'False
               Top             =   450
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Enabled         =   0   'False
               Height          =   300
               Index           =   1
               Left            =   2940
               Style           =   1  'Graphical
               TabIndex        =   6
               TabStop         =   0   'False
               Top             =   1170
               Width           =   315
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   1
               Left            =   1800
               TabIndex        =   5
               Top             =   1170
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDOH 
               Height          =   300
               Left            =   1800
               TabIndex        =   2
               Top             =   450
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   12
               Mask            =   "##-####-##-#"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtLicenseNum 
               Height          =   315
               Left            =   1800
               TabIndex        =   4
               TabStop         =   0   'False
               Top             =   810
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   10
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
            Begin VB.Label lblDOH 
               BackColor       =   &H00FFFFFF&
               Caption         =   "หมายเลขเครื่องจักรกล"
               ForeColor       =   &H000000FF&
               Height          =   255
               Left            =   180
               TabIndex        =   52
               Top             =   450
               Width           =   1560
            End
            Begin VB.Label lblLicenseNum 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "หมายเลขทะเบียน"
               ForeColor       =   &H000000FF&
               Height          =   255
               Left            =   345
               TabIndex        =   51
               Top             =   810
               Width           =   1395
            End
            Begin VB.Label lblExpDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "วันสิ้นอายุภาษี"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   600
               TabIndex        =   35
               Top             =   1170
               Width           =   1080
            End
         End
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   345
            Left            =   10005
            TabIndex        =   9
            Top             =   1035
            Width           =   1410
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   345
            Left            =   10005
            TabIndex        =   10
            Top             =   1425
            Width           =   1410
         End
         Begin VB.CommandButton cmdAddGroup 
            Caption         =   "เพิ่มเป็นชุด"
            Height          =   345
            Left            =   10005
            TabIndex        =   7
            Top             =   255
            Width           =   1410
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   345
            Left            =   10005
            TabIndex        =   8
            Top             =   640
            Width           =   1410
         End
         Begin VB.CommandButton cmdSaveList 
            Caption         =   "บันทึกรายการ"
            Height          =   345
            Left            =   10005
            TabIndex        =   11
            Top             =   255
            Width           =   1410
         End
         Begin VB.CommandButton cmdCancelList 
            Caption         =   "ยกเลิกรายการ"
            Height          =   345
            Left            =   10005
            TabIndex        =   12
            Top             =   640
            Width           =   1410
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4155
         TabIndex        =   0
         Top             =   210
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3390
         Left            =   120
         TabIndex        =   25
         Top             =   600
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   5980
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         UseEvenOddColor =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         BackColorBkg    =   16777215
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS155.frx":0000
         FormatStyle(2)  =   "frmEMSS155.frx":00E0
         FormatStyle(3)  =   "frmEMSS155.frx":023C
         FormatStyle(4)  =   "frmEMSS155.frx":02EC
         FormatStyle(5)  =   "frmEMSS155.frx":03A0
         FormatStyle(6)  =   "frmEMSS155.frx":0478
         FormatStyle(7)  =   "frmEMSS155.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS155.frx":0550
      End
      Begin EMS.SmartTextBox txtRegNo 
         Height          =   315
         Left            =   6540
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   210
         Width           =   585
         _ExtentX        =   1032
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
         Caption         =   "ครั้งที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6105
         TabIndex        =   49
         Top             =   240
         Width           =   375
      End
      Begin VB.Label lblMSG 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   7935
         TabIndex        =   48
         Top             =   270
         Width           =   1065
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3420
         TabIndex        =   24
         Top             =   240
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   21
      Top             =   6720
      Width           =   1335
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
Attribute VB_Name = "frmEMSS155"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS155"
Private Const SCREEN_ID = "EMSS155"
Private Const TITLE_NAME = "การต่ออายุภาษีเครื่องจักรกล"

Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private iModeDetail As Enum_ScrMode
Private iModeOption As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_Reason As CgrdArray
Private mCArray_Equip As CgrdArray

Private FlagApprReg As Boolean
Private Appr As Boolean
Private Cancel As Boolean
Private mDOC_DATE As String
Private REG_ID As String
Private DOHID As String
Private OldStatus As String
Private OldExpDate As String
Private OldReasonCode As String

Private rpt As clsReport
Private mErrCode As Long

Private Const CONST_COL_COUNT = 26
Private Const CONST_COL_COUNT_REASON = 2
Private Const CONST_COL_COUNT_EQUIP = 17
Private mHandleHilight As Boolean
Private Enum COL
   ORDER_NO = 0
   DOH_NO
   License_Num
   Reg_Exp_Date
   OWNER_ORG_CODE
   OWNER_ORG_NAME
   
   'Hide
   
   DOH_ID
   
   Old_Reg_Exp_Date
   RENT_ORG_CODE
   RENT_ORG_NAME
   EQ_STATUS
   EQ_STATUS_NAME
   
   'Header
   
   EQ_REG_ID
   BUDGET_YEAR
   Upd_Equip_Status
   DOC_DATE
   Create_User
   Create_DateTime
   Update_User
   Update_DateTime
   LICENSE_DATE
End Enum

Private Enum EQUIP
   DOH_ID = 0
   DOH_NO
   License_Num
   OWNER_ORG_ID
   OWNER_ORG_NAME
   OWNER_ORG_CODE
   RENT_ORG_ID
   RENT_ORG_CODE
   RENT_ORG_NAME
   EQ_STATUS
   EQ_STATUS_NAME
   Old_Reg_Exp_Date
   License_Prv_ID
   PRV_NAME
   LICENSE_DATE
   
End Enum

'==================================== SUB PROGRAM ==============================
Private Sub ClearFieldNonHeader()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> txtRegNo.Text Then
           obj.Text = ""
       End If

      If TypeOf obj Is OptionButton Then
         obj.value = False
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Then
            If obj.Index <> 0 Then obj.Text = ClearMskEd(obj)
         Else
            obj.Text = ClearMskEd(obj)
         End If
      End If
   Next obj

   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   
   cmdApprReg.Visible = False
   cmdCancelReg.Visible = False
   lblMSG.Caption = ""
   
   
BEFORE_EXIT:

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonHeader", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
   mskDate(0).Text = ClearMskEd(mskDate(0))
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle

   mskDOH.Text = ClearMskEd(mskDOH)
   txtLicenseNum.Text = ""
   mskDate(1).Text = gConstMskDate
   txtORG_Code_Owner.Text = ""
   txtORG_Name_Owner.Text = ""
   txtORG_Code_Renter.Text = ""
   txtORG_Name_Renter.Text = ""
   txtEQ_Status_Code.Text = ""
   txtEQ_Status_Name.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   mskDate(0).enabled = pFlag
   cmdDate(0).enabled = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlDetail(pFlag As Boolean)
On Error GoTo ErrHandle

   mskDOH.enabled = pFlag And iModeDetail = Add
   cmdDOH.enabled = pFlag And iModeDetail = Add
   txtLicenseNum.Locked = Not pFlag Or iModeDetail <> Add
   
   mskDate(1).enabled = pFlag
   cmdDate(1).enabled = pFlag

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Public Sub SetModeDetail(pMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case pMode
      Case Initial
         grdData.enabled = True
         cmdAddGroup.Visible = True: cmdAddGroup.enabled = False
         cmdAddList.Visible = True: cmdAddList.enabled = False
         cmdEditList.Visible = True: cmdEditList.enabled = False
         cmdDeleteList.Visible = True: cmdDeleteList.enabled = False
         cmdSaveList.Visible = False
         cmdCancelList.Visible = False
      Case Add
         grdData.enabled = False
         cmdAddGroup.Visible = False
         cmdAddList.Visible = False
         cmdAddList.enabled = False
         cmdEditList.Visible = False
         cmdDeleteList.Visible = False
         cmdSaveList.Visible = True
         cmdCancelList.Visible = True
      Case Ready
         If mCArray.ItemCount > 0 Then
            grdData.enabled = True
            cmdAddGroup.Visible = True: cmdAddGroup.enabled = True
            cmdAddList.Visible = True: cmdAddList.enabled = True
            cmdEditList.Visible = True: cmdEditList.enabled = True
            cmdDeleteList.Visible = True: cmdDeleteList.enabled = True
            cmdSaveList.Visible = False
            cmdCancelList.Visible = False
         Else
            grdData.enabled = True
            cmdAddGroup.Visible = True: cmdAddGroup.enabled = True
            cmdAddList.Visible = True: cmdAddList.enabled = True
            cmdEditList.Visible = True: cmdEditList.enabled = False
            cmdDeleteList.Visible = True: cmdDeleteList.enabled = False
            cmdSaveList.Visible = False
            cmdCancelList.Visible = False
         End If
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@

   If Not Validate_Date(mskDate(0).Text, True, , lblDocDate.Caption) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.ItemCount > 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดการต่ออายุภาษี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAddList.enabled Then
         cmdAddList.SetFocus
      ElseIf cmdSaveList.enabled Then
         cmdSaveList.SetFocus
      ElseIf mskDOH.enabled Then
         mskDOH.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateEquipRegister() As Boolean
On Error GoTo ErrHandle

   ValidateEquipRegister = False
   
   If mskDOH.Text = ClearMskEd(mskDOH) Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDOH.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDOH.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtLicenseNum.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblLicenseNum.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLicenseNum.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtORG_Code_Owner.Text) = "" Or Trim$(txtORG_Code_Renter.Text) = "" _
      Or Trim$(txtEQ_Status_Code.Text) = "" Then
      
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDOH.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDOH.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, True, , lblExpDate.Caption, , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateEquipRegister = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRespDoc")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function LoadDataEquip() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim pData(CONST_COL_COUNT_EQUIP) As String
   Dim NO As String
   Dim License As String
   Dim msg As String
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_DOH_ID As String
   Dim out_DOH_NO As String
   Dim out_LICENSE_NUM As String
   Dim out_OWNER_ORG_ID As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_OWNER_ORG_CODE As String
   Dim out_RENT_ORG_ID As String
   Dim out_RENT_ORG_CODE As String
   Dim out_RENT_ORG_NAME As String
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   Dim out_OLD_REG_EXP_DATE As String
   
   Dim out_LICENSE_PRV_ID As String
   Dim out_PRV_NAME As String
   Dim out_LICENSE_DATE  As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_DOH_ID As Long
   Dim lng_DOH_NO As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_OWNER_ORG_ID As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_OWNER_ORG_CODE As Long
   Dim lng_RENT_ORG_ID As Long
   Dim lng_RENT_ORG_CODE As Long
   Dim lng_RENT_ORG_NAME As Long
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   
   Dim lng_OLD_REG_EXP_DATE As Long
   
   Dim lng_LICENSE_PRV_ID As Long
   Dim lng_PRV_NAME As Long
   Dim lng_LICENSE_DATE  As Long
   Dim blnEOF As Boolean
   
   Dim Rowcount As Long
   Dim i As Long

   LoadDataEquip = False
   
   Call mCArray_Equip.init(CONST_COL_COUNT_EQUIP)
   mCArray_Equip.Clear
   
   If mskDOH.Text <> ClearMskEd(mskDOH) Then
      NO = Replace(mskDOH.Text, "-", "")
   End If
   
   License = Trim$(txtLicenseNum.Text)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", License) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_GetEqStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If NO <> "" Then msg = "รายละเอียดเครื่องจักรกลหมายเลข " & mskDOH.Text
   If License <> "" And NO <> "" Then msg = msg & " ที่มีหมายเลขทะเบียน " & License
   
   If License <> "" And NO = "" Then msg = "รายละเอียดเครื่องจักรกลหมายเลขทะเบียน " & License
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , msg) Then GoTo BEFORE_EXIT

   out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   out_OWNER_ORG_ID = SASDGetValue(gSaSc, rcode, "OWNER_ORG_ID")
   out_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   out_OWNER_ORG_CODE = SASDGetValue(gSaSc, rcode, "OWNER_ORG_CODE")
   out_RENT_ORG_ID = SASDGetValue(gSaSc, rcode, "RENT_ORG_ID")
   out_RENT_ORG_CODE = SASDGetValue(gSaSc, rcode, "RENT_ORG_CODE")
   out_RENT_ORG_NAME = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME")
   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   
   out_OLD_REG_EXP_DATE = SASDGetValue(gSaSc, rcode, "OLD_REG_EXP_DATE")
   
   out_LICENSE_PRV_ID = SASDGetValue(gSaSc, rcode, "LICENSE_PRV_ID")
   out_PRV_NAME = SASDGetValue(gSaSc, rcode, "PRV_NAME")
   out_LICENSE_DATE = SASDGetValue(gSaSc, rcode, "LICENSE_DATE")
   
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_DOH_ID = 1
   lng_DOH_NO = 1
   lng_LICENSE_NUM = 1
   lng_OWNER_ORG_ID = 1
   lng_OWNER_ORG_NAME = 1
   lng_OWNER_ORG_CODE = 1
   lng_RENT_ORG_ID = 1
   lng_RENT_ORG_CODE = 1
   lng_RENT_ORG_NAME = 1
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   
   lng_OLD_REG_EXP_DATE = 1
   
   lng_LICENSE_PRV_ID = 1
   lng_PRV_NAME = 1
   lng_LICENSE_DATE = 1
    For i = 0 To Rowcount - 1
      pData(EQUIP.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      pData(EQUIP.DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      pData(EQUIP.License_Num) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      pData(EQUIP.OWNER_ORG_ID) = Trim$(GetParam(out_OWNER_ORG_ID, lng_OWNER_ORG_ID, blnEOF))
      pData(EQUIP.OWNER_ORG_NAME) = Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))
      pData(EQUIP.OWNER_ORG_CODE) = Trim$(GetParam(out_OWNER_ORG_CODE, lng_OWNER_ORG_CODE, blnEOF))
      pData(EQUIP.RENT_ORG_ID) = Trim$(GetParam(out_RENT_ORG_ID, lng_RENT_ORG_ID, blnEOF))
      pData(EQUIP.RENT_ORG_CODE) = Trim$(GetParam(out_RENT_ORG_CODE, lng_RENT_ORG_CODE, blnEOF))
      pData(EQUIP.RENT_ORG_NAME) = Trim$(GetParam(out_RENT_ORG_NAME, lng_RENT_ORG_NAME, blnEOF))
      pData(EQUIP.EQ_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(EQUIP.EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      pData(EQUIP.Old_Reg_Exp_Date) = modDate.ThaiDate(Trim$(GetParam(out_OLD_REG_EXP_DATE, lng_OLD_REG_EXP_DATE, blnEOF)))
      
      pData(EQUIP.License_Prv_ID) = Trim$(GetParam(out_LICENSE_PRV_ID, lng_LICENSE_PRV_ID, blnEOF))
      pData(EQUIP.PRV_NAME) = Trim$(GetParam(out_PRV_NAME, lng_PRV_NAME, blnEOF))
      pData(EQUIP.LICENSE_DATE) = modDate.ThaiDate(GetParam(out_LICENSE_DATE, lng_LICENSE_DATE, blnEOF))
      mCArray_Equip.Add pData
   Next i

   LoadDataEquip = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEquip")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim i As Long

   Dim pData(CONST_COL_COUNT) As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Eq_Reg_ID As String
   Dim out_Budget_Year As String
   Dim out_Upd_Equip_Status As String
   Dim out_DOC_DATE As String
   Dim out_Create_User As String
   Dim out_Create_DateTime As String
   Dim out_Update_User  As String
   Dim out_Update_DateTime As String
   Dim out_DOH_ID As String
   
   Dim out_REG_REASON_NAME As String
   Dim out_REG_EXP_DATE As String
   Dim out_OLD_REG_EXP_DATE As String
   Dim out_DOH_NO As String
   Dim out_LICENSE_NUM As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_OWNER_ORG_CODE As String
   Dim out_RENT_ORG_CODE As String
   Dim out_RENT_ORG_NAME As String
   Dim out_EQ_STATUS  As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Eq_Reg_ID As Long
   Dim lng_Budget_Year As Long
   Dim lng_Upd_Equip_Status As Long
   Dim lng_DOC_DATE As Long
   Dim lng_Create_User As Long
   Dim lng_Create_DateTime As Long
   Dim lng_Update_User  As Long
   Dim lng_Update_DateTime As Long
   Dim lng_DOH_ID As Long
   Dim lng_REG_REASON_NAME As Long
   Dim lng_REG_EXP_DATE As Long
   Dim lng_OLD_REG_EXP_DATE As Long
   Dim lng_DOH_NO As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_OWNER_ORG_CODE As Long
   Dim lng_RENT_ORG_CODE As Long
   Dim lng_RENT_ORG_NAME As Long
   Dim lng_EQ_STATUS  As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   mDOC_DATE = DateDMY2YMD(mskDate(0))
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", mDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_REG_NO", txtRegNo.Text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_GetEquipRegister", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_Eq_Reg_ID = SASDGetValue(gSaSc, rcode, "EQ_REG_ID")
   out_Budget_Year = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_Upd_Equip_Status = SASDGetValue(gSaSc, rcode, "UPD_EQUIP_STATUS")
   out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   out_Create_User = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_Create_DateTime = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_Update_User = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_Update_DateTime = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
   
   out_REG_REASON_NAME = SASDGetValue(gSaSc, rcode, "REG_REASON_NAME")
   out_REG_EXP_DATE = SASDGetValue(gSaSc, rcode, "REG_EXP_DATE")
   out_OLD_REG_EXP_DATE = SASDGetValue(gSaSc, rcode, "OLD_REG_EXP_DATE")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   out_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   out_OWNER_ORG_CODE = SASDGetValue(gSaSc, rcode, "OWNER_ORG_CODE")
   out_RENT_ORG_CODE = SASDGetValue(gSaSc, rcode, "RENT_ORG_CODE")
   out_RENT_ORG_NAME = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME")
   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_Eq_Reg_ID = 1
   lng_Budget_Year = 1
   lng_Upd_Equip_Status = 1
   lng_DOC_DATE = 1
   lng_Create_User = 1
   lng_Create_DateTime = 1
   lng_Update_User = 1
   lng_Update_DateTime = 1
   lng_DOH_ID = 1
   
   lng_REG_REASON_NAME = 1
   lng_REG_EXP_DATE = 1
   lng_OLD_REG_EXP_DATE = 1
   lng_DOH_NO = 1
   lng_LICENSE_NUM = 1
   lng_OWNER_ORG_NAME = 1
   lng_OWNER_ORG_CODE = 1
   lng_RENT_ORG_CODE = 1
   lng_RENT_ORG_NAME = 1
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   
    For i = 0 To Rowcount - 1
      pData(COL.ORDER_NO) = i + 1
      pData(COL.EQ_REG_ID) = Trim$(GetParam(out_Eq_Reg_ID, lng_Eq_Reg_ID, blnEOF))
      pData(COL.BUDGET_YEAR) = Trim$(GetParam(out_Budget_Year, lng_Budget_Year, blnEOF))
      pData(COL.Upd_Equip_Status) = Trim$(GetParam(out_Upd_Equip_Status, lng_Upd_Equip_Status, blnEOF))
      pData(COL.DOC_DATE) = modDate.ThaiDate(Trim$(GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF)))
      pData(COL.Create_User) = Trim$(GetParam(out_Create_User, lng_Create_User, blnEOF))
      pData(COL.Create_DateTime) = modDate.ThaiDate(Trim$(GetParam(out_Create_DateTime, lng_Create_DateTime, blnEOF)))
      pData(COL.Update_User) = Trim$(GetParam(out_Update_User, lng_Update_User, blnEOF))
      pData(COL.Update_DateTime) = modDate.ThaiDate(Trim$(GetParam(out_Update_DateTime, lng_Update_DateTime, blnEOF)))
      pData(COL.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      
      pData(COL.Reg_Exp_Date) = modDate.ThaiDate(Trim$(GetParam(out_REG_EXP_DATE, lng_REG_EXP_DATE, blnEOF)))

      pData(COL.Old_Reg_Exp_Date) = modDate.ThaiDate(Trim$(GetParam(out_OLD_REG_EXP_DATE, lng_OLD_REG_EXP_DATE, blnEOF)))
      pData(COL.DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      pData(COL.License_Num) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      pData(COL.OWNER_ORG_NAME) = Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))
      pData(COL.OWNER_ORG_CODE) = Trim$(GetParam(out_OWNER_ORG_CODE, lng_OWNER_ORG_CODE, blnEOF))
      pData(COL.RENT_ORG_CODE) = Trim$(GetParam(out_RENT_ORG_CODE, lng_RENT_ORG_CODE, blnEOF))
      pData(COL.RENT_ORG_NAME) = Trim$(GetParam(out_RENT_ORG_NAME, lng_RENT_ORG_NAME, blnEOF))
      pData(COL.EQ_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))

      mCArray.Add pData
    Next i
    REG_ID = pData(COL.EQ_REG_ID)
    If pData(COL.Upd_Equip_Status) = modConstants.UPD_EQUIP_STATUS_NON_CODE Then
      lblMSG.Caption = modConstants.UPD_EQUIP_STATUS_NON_NAME
    ElseIf pData(COL.Upd_Equip_Status) = modConstants.UPD_EQUIP_STATUS_APP_CODE Then
      lblMSG.Caption = modConstants.UPD_EQUIP_STATUS_APP_NAME
    Else
      lblMSG.Caption = ""
    End If
   
   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim docDate As String
   Dim Status As String
   
   Dim DOH_ID As String
   Dim Reg_Exp_Date As String
   Dim Old_Reg_Exp_Date As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Eq_Reg_ID As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Eq_Reg_ID As Long
   
   Dim i As Long
   Dim Rowcount As Long
   Dim blnEOF As Boolean
  
   SaveData = False

   docDate = DateDMY2YMD(mskDate(0).Text)
   Status = UPD_EQUIP_STATUS_NON_CODE
   
   pSASD = gSaSc.SASDAlloc
   
   If FlagApprReg = True Then
   
      '================== HEADER ==================
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EQ_REG_ID", REG_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT

      If Appr = True Then
      
         If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", UPD_EQUIP_STATUS_APP_CODE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
         
         '================== DETAIL ==================
         For i = 1 To mCArray.ItemCount
            DOH_ID = Trim$((mCArray(i, COL.DOH_ID)))
            Reg_Exp_Date = DateDMY2YMD(Trim$((mCArray(i, COL.Reg_Exp_Date))))
          
      
            If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", DOH_ID, i) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "REG_EXP_DATE", Reg_Exp_Date, i) Then GoTo BEFORE_EXIT
         Next i
         
         If Not modUtil.CallService(gSaSc, "E1_ApprEquipRegister", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
         
      Else 'Cancel = True
         If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", UPD_EQUIP_STATUS_NON_CODE) Then GoTo BEFORE_EXIT
         
         '================== DETAIL ==================
         For i = 1 To mCArray.ItemCount
            DOH_ID = Trim$((mCArray(i, COL.DOH_ID)))
            
            If Trim$((mCArray(i, COL.Old_Reg_Exp_Date))) <> "" Then
               Old_Reg_Exp_Date = DateDMY2YMD(Trim$((mCArray(i, COL.Old_Reg_Exp_Date))))
            Else
               Old_Reg_Exp_Date = ""
            End If
            
         
            If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", DOH_ID, i) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_REG_EXP_DATE", Old_Reg_Exp_Date, i) Then GoTo BEFORE_EXIT
         Next i
         
         If Not modUtil.CallService(gSaSc, "E1_CancelEquipRegister", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
         
      End If

      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Else
   
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EQ_REG_NO", Trim$(txtRegNo.Text)) Then GoTo BEFORE_EXIT

      '================== DETAIL ==================
      For i = 1 To mCArray.ItemCount
         DOH_ID = Trim$((mCArray(i, COL.DOH_ID)))
         
         Reg_Exp_Date = DateDMY2YMD(Trim$((mCArray(i, COL.Reg_Exp_Date))))
         
         If Trim$((mCArray(i, COL.Old_Reg_Exp_Date))) <> "" Then
            Old_Reg_Exp_Date = DateDMY2YMD(Trim$((mCArray(i, COL.Old_Reg_Exp_Date))))
         Else
            Old_Reg_Exp_Date = ""
         End If
      
      
         If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_REG_ID", REG_ID, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", DOH_ID, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "REG_EXP_DATE", Reg_Exp_Date, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_REG_EXP_DATE", Old_Reg_Exp_Date, i) Then GoTo BEFORE_EXIT
      Next i

      If iMode = Add Then
         If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", docDate) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", Status) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
         If Not modUtil.CallService(gSaSc, "E1_InsEquipRegister", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
         txtRegNo.Text = gSaSc.SASDGetValue(rcode, "EQ_REG_NO")
         
         out_Eq_Reg_ID = SASDGetValue(gSaSc, rcode, "EQ_REG_ID")
         Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
         lng_Eq_Reg_ID = 1
         
         For i = 0 To Rowcount - 1
            REG_ID = Trim$(GetParam(out_Eq_Reg_ID, lng_Eq_Reg_ID, blnEOF))
         Next i
   
      ElseIf iMode = edit Then
         If Not SASDAddVar(gSaSc, pSASD, "EQ_REG_ID", REG_ID) Then GoTo BEFORE_EXIT

         If Not modUtil.CallService(gSaSc, "E1_UpdEquipRegister", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
      End If
      
   End If
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   DeleteData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_REG_ID", REG_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_DelEquipRegister", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   PrintReport = False
   Dim sdocDate As String
'#############  Load Form Preview ################
   sdocDate = DateDMY2YMD(mskDate(0).Text)
   Set rpt = New clsRptEMSF106
   Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call rpt.AddParam(REG_ID, "EQ_REG_ID")
   Call rpt.AddParam(sdocDate, "DOC_DATE")
   Call rpt.AddParam(txtRegNo.Text, "EQ_REG_NO")
  
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
   
'#############  Preview report  ################

   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
   
'############# show report  ################

   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
   PrintReport = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArray_Reason = New CgrdArray
   Set mCArray_Equip = New CgrdArray

   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdApprReg.tag = "APPROVE"
   cmdCancelReg.tag = "CANCEL_APPROVE"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   

   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

   iMode = Initial
   iModeDetail = Initial
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControl(True)
   Call SetControlDetail(False)
   
   cmdApprReg.Visible = False
   cmdCancelReg.Visible = False
   lblMSG.Caption = ""
   
   FlagApprReg = False
   Appr = False
   Cancel = False
   mHandleHilight = False
   
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mskDOH.Mask = gConstMachineMask9
   Else
      mskDOH.Mask = gConstMachineMask8
   End If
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set mCArray_Reason = Nothing
   Set mCArray_Equip = Nothing
   Set frmEMSS155 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT GRID ======================================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันสิ้นอายุภาษี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ ฯ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Function

Private Sub FocusGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT

   If grdData.row = -1 Then
      grdData.row = 0
   End If
   
   If mCArray.data(grdData.row, COL.Reg_Exp_Date) <> "" Then
      mskDate(1).Text = mCArray.data(grdData.row, COL.Reg_Exp_Date)
   End If
      
   DOHID = mCArray(grdData.row, COL.DOH_ID)
   mskDOH.Text = mCArray(grdData.row, COL.DOH_NO)
   txtLicenseNum.Text = mCArray(grdData.row, COL.License_Num)
   

   If Validate_Date(mCArray(grdData.row, COL.Reg_Exp_Date), True, , , False, False) Then mskDate(1).Text = mCArray(grdData.row, COL.Reg_Exp_Date)

  
   txtORG_Code_Owner.Text = mCArray(grdData.row, COL.OWNER_ORG_CODE)
   txtORG_Name_Owner.Text = mCArray(grdData.row, COL.OWNER_ORG_NAME)
   txtORG_Code_Renter.Text = mCArray(grdData.row, COL.RENT_ORG_CODE)
   txtORG_Name_Renter.Text = mCArray(grdData.row, COL.RENT_ORG_NAME)
   txtEQ_Status_Code.Text = mCArray(grdData.row, COL.EQ_STATUS)
   txtEQ_Status_Name.Text = mCArray(grdData.row, COL.EQ_STATUS_NAME)


   If mCArray.data(grdData.row, COL.Upd_Equip_Status) = modConstants.UPD_EQUIP_STATUS_NON_CODE Then
         lblMSG.Caption = modConstants.UPD_EQUIP_STATUS_NON_NAME
         cmdApprReg.Visible = True And (iMode = Ready)
         cmdCancelReg.Visible = False
   ElseIf mCArray.data(grdData.row, COL.Upd_Equip_Status) = modConstants.UPD_EQUIP_STATUS_APP_CODE Then
         lblMSG.Caption = modConstants.UPD_EQUIP_STATUS_APP_NAME
         cmdApprReg.Visible = False
         cmdCancelReg.Visible = True And (iMode = Ready)
   End If

   txtCreateUser.Text = mCArray.data(grdData.row, COL.Create_User)
   txtCreateDate.Text = mCArray.data(grdData.row, COL.Create_DateTime)
   txtUpdateUser.Text = mCArray.data(grdData.row, COL.Update_User)
   txtUpdateDate.Text = mCArray.data(grdData.row, COL.Update_DateTime)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub
Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call FocusGrid
 

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

''======================================= CONTROL BUTTON ================================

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      mCArray.Clear
      mCGridEx.Rebind
      iMode = Initial
      iModeDetail = Initial
      Call SetMode(Me, iMode)
      Call SetModeDetail(iModeDetail)
      Call SetControl(True)
      Call SetControlDetail(False)
      Call ClearField
   ElseIf iMode = edit Then
      If Not LoadData Then GoTo BEFORE_EXIT
      iMode = Ready
      iModeDetail = Initial
      Call SetMode(Me, iMode)
      Call SetModeDetail(iModeDetail)
      Call SetControl(True)
      Call SetControlDetail(False)
      Call FocusGrid
   End If

   mLock.UnlockUI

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS155_1
   Set frm = New frmEMSS155_1

   Load frm
    frm.Show vbModal

   mDOC_DATE = frm.mDOC_DATE

   If mDOC_DATE = "" Then GoTo BEFORE_EXIT
   mskDate(0).Text = mDOC_DATE
   txtRegNo.Text = frm.GET_REG_NO
   If Not LoadData Then
      Call ClearFieldNonHeader
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   iModeDetail = Initial
      
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControl(True)
   Call SetControlDetail(False)
   Call FocusGrid
   
   If lblMSG = modConstants.UPD_EQUIP_STATUS_APP_NAME Then
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If
      
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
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
   
   iMode = Add
   iModeDetail = Ready
   mCArray.Clear
   
   Call ClearField
   Call ClearDetailField
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControl(True)
   Call SetControlDetail(False)
   
   mCGridEx.Rebind
   
   cmdApprReg.Visible = False
   cmdCancelReg.Visible = False
   
   FlagApprReg = False
   Appr = False
   Cancel = False
   
   mLock.UnlockUI
   mskDate(0).SetFocus
   
BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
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

   iMode = edit
   iModeDetail = Ready
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(True)
   
   mskDate(0).enabled = False
   cmdDate(0).enabled = False
   grdData.enabled = True
   
   cmdApprReg.Visible = False
   cmdCancelReg.Visible = False
   
   FlagApprReg = False
   Appr = False
   Cancel = False
   
   mLock.UnlockUI
   If mskDOH.enabled Then mskDOH.SetFocus

BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

   Screen.MousePointer = vbHourglass

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
      
   Call LoadData

   iMode = Ready
   iModeDetail = Initial

   Call FocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(False)

   FlagApprReg = False
   Appr = False
   Cancel = False

   mLock.UnlockUI
   Screen.MousePointer = vbDefault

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT

   
   iMode = Initial
   iModeDetail = Initial
   Call ClearField
   Call SetControl(True)
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(False)
   
   FlagApprReg = False
   Appr = False
   Cancel = False
   
   Screen.MousePointer = vbDefault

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

   Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT
   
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index <> 0 Then GoTo BEFORE_EXIT
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call ClearFieldNonHeader
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Index = 1 And iModeDetail = Add Then GoTo BEFORE_EXIT
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDOH_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtORG_Code_Owner.Text = ""
   txtORG_Name_Owner.Text = ""
   txtORG_Code_Renter.Text = ""
   txtORG_Name_Renter.Text = ""
   txtEQ_Status_Code.Text = ""
   txtEQ_Status_Name.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDOH_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'================================== EVENT OPTION ======================================


'================================== EVENT KEYDOWN ======================================

Private Sub mskDOH_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT

   If Not LoadDataEquip Then GoTo BEFORE_EXIT
   Call FillDataDoh
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDOH_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLicenseNum_Change()
On Error GoTo ErrHandle

   txtORG_Code_Owner.Text = ""
   txtORG_Name_Owner.Text = ""
   txtORG_Code_Renter.Text = ""
   txtORG_Name_Renter.Text = ""
   txtEQ_Status_Code.Text = ""
   txtEQ_Status_Name.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLicenseNum_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLicenseNum_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT

   If Not LoadDataEquip Then GoTo BEFORE_EXIT

   If mCArray_Equip.ItemCount = 1 Then
      Call FillDataDoh
   Else
      Dim frmLookup As frmEMSS193
      Set frmLookup = New frmEMSS193
   
      frmLookup.setLICENSE_NUM = Trim$(txtLicenseNum.Text)

      Load frmLookup
      frmLookup.Show vbModal, Me
      If frmLookup.Cancel Then GoTo BEFORE_EXIT
      mskDOH.Text = frmLookup.getDOH_NO

      Call LoadDataEquip
      Call FillDataDoh
   End If
      

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtInsurPurchase_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function FillDataDoh()
On Error GoTo ErrHandle
mHandleHilight = True
   mskDOH.Text = mCArray_Equip(1, EQUIP.DOH_NO)
   txtLicenseNum.Text = mCArray_Equip(1, EQUIP.License_Num)
   txtORG_Code_Owner.Text = mCArray_Equip(1, EQUIP.OWNER_ORG_CODE)
   txtORG_Name_Owner.Text = mCArray_Equip(1, EQUIP.OWNER_ORG_NAME)
   txtORG_Code_Renter.Text = mCArray_Equip(1, EQUIP.RENT_ORG_CODE)
   txtORG_Name_Renter.Text = mCArray_Equip(1, EQUIP.RENT_ORG_NAME)
   txtEQ_Status_Code.Text = mCArray_Equip(1, EQUIP.EQ_STATUS)
   txtEQ_Status_Name.Text = mCArray_Equip(1, EQUIP.EQ_STATUS_NAME)
   If mCArray_Equip(1, EQUIP.Old_Reg_Exp_Date) <> "" Or mCArray_Equip(1, EQUIP.LICENSE_DATE) <> "" Then
      mskDate(1).Text = IIf(mCArray_Equip(1, EQUIP.Old_Reg_Exp_Date) <> "", mCArray_Equip(1, EQUIP.Old_Reg_Exp_Date), mCArray_Equip(1, EQUIP.LICENSE_DATE))
      mLock.UnlockUI
      mskDate(1).SetFocus
      mskDate(1).SelStart = 8
      mskDate(1).SelLength = 2
   Else
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskDate(1))
   End If
   
   DOHID = mCArray_Equip(1, EQUIP.DOH_ID)
   OldExpDate = mCArray_Equip(1, EQUIP.Old_Reg_Exp_Date)
   
BEFORE_EXIT:
mHandleHilight = False
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataDoh")
   Err.Raise gErrhandler.LastErrNo, "FillDataDoh", gErrhandler.LastErrMsg
End Function
'======================================= EVENT BUTTON ================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub cmdCancelList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iModeDetail = Ready
   
   If mCArray.ItemCount > 0 Then
      Call SetControlDetail(True)
      txtLicenseNum.Locked = True
   Else
      Call SetControlDetail(False)
   End If
   
   Call ClearDetailField
   Call SetModeDetail(iModeDetail)
   Call FocusGrid
   cmdSave.enabled = True
   cmdCancel.enabled = True
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddGroup_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Cnt As Long
   Dim i As Long
   Dim j As Long
   Dim flag As Boolean
   
   Dim data(CONST_COL_COUNT) As String

   Dim frm As frmEMSS178
   Set frm = New frmEMSS178

   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      Cnt = frm.data.ItemCount
   End If
   
   If Cnt > 0 Then
      For i = 1 To Cnt
      
         '=============== Check Duplicate ===============
         
         For j = 1 To mCArray.ItemCount
            If frm.getDOH_ID(i) = mCArray(j, COL.DOH_ID) Then
               flag = True
            End If
         Next j
      
         If flag = False Then
            data(COL.ORDER_NO) = mCArray.ItemCount + 1
            data(COL.DOH_ID) = frm.getDOH_ID(i)
            data(COL.DOH_NO) = frm.getDOH_NO(i)
            data(COL.License_Num) = frm.getLICENSE_NUM(i)
            
            data(COL.Reg_Exp_Date) = frm.getEXP_DATE
            
            data(COL.OWNER_ORG_CODE) = frm.getOWNER_ORG_CODE(i)
            data(COL.OWNER_ORG_NAME) = frm.getOWNER_ORG_NAME(i)
            data(COL.Old_Reg_Exp_Date) = ""
            
            data(COL.RENT_ORG_CODE) = frm.getRENT_ORG_CODE(i)
            data(COL.RENT_ORG_NAME) = frm.getRENT_ORG_NAME(i)
            data(COL.EQ_STATUS) = frm.getEQ_STATUS(i)
            data(COL.EQ_STATUS_NAME) = frm.getEQ_STATUS_NAME(i)
         
            mCArray.Add data
         End If
      Next i
   
      mCGridEx.Rebind
      Call FocusGrid
      
      mskDate(1).enabled = False
      cmdDate(1).enabled = False
      
      cmdEditList.Visible = True
      cmdDeleteList.Visible = True
      
      iModeDetail = Ready
      Call SetModeDetail(iModeDetail)
   End If
  
   Unload frm
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeDetail = Add
   Call SetModeDetail(iModeDetail)
   Call SetControlDetail(True)
   Call ClearDetailField
   mLock.UnlockUI
   mskDOH.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   iModeDetail = edit
   Call MyCmdSaveList_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   sRow = grdData.row
   
   mCArray.Remove (grdData.row)
   mCGridEx.Rebind

   mLock.UnlockUI
   If Not grdData.ItemCount > 0 Then
      iModeDetail = Ready
      Call SetModeDetail(iModeDetail)
      Call ClearDetailField
   End If

   grdData.row = sRow
   Call grdData_RowColChange(grdData.row, 1)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If mskDOH.Text = mCArray(i, COL.DOH_NO) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, lblDOH.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Next
   
   If Not MyCmdSaveList_Click Then GoTo BEFORE_EXIT
   Call ClearDetailField

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyCmdSaveList_Click() As Boolean
On Error GoTo ErrHandle
MyCmdSaveList_Click = False
   If Not ValidateEquipRegister Then GoTo BEFORE_EXIT

   Dim data(CONST_COL_COUNT) As String
   Dim row As Long
   
   row = grdData.row
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If mskDOH.Text = mCArray(i, COL.DOH_NO) And i <> grdData.row Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, lblDOH.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Next
   
   If grdData.ItemCount = 0 Then
      data(COL.ORDER_NO) = 1
   Else
      data(COL.ORDER_NO) = grdData.ItemCount + 1
   End If
   
   data(COL.DOH_ID) = DOHID
   data(COL.DOH_NO) = mskDOH.Text
   data(COL.License_Num) = Trim$(txtLicenseNum.Text)
   
   data(COL.Reg_Exp_Date) = mskDate(1).Text

   data(COL.OWNER_ORG_CODE) = Trim$(txtORG_Code_Owner.Text)
   data(COL.OWNER_ORG_NAME) = Trim$(txtORG_Name_Owner.Text)
   data(COL.RENT_ORG_CODE) = Trim$(txtORG_Code_Renter.Text)
   data(COL.RENT_ORG_NAME) = Trim$(txtORG_Name_Renter.Text)
   data(COL.EQ_STATUS) = Trim$(txtEQ_Status_Code.Text)
   data(COL.EQ_STATUS_NAME) = Trim$(txtEQ_Status_Name.Text)

      
   data(COL.Old_Reg_Exp_Date) = OldExpDate
   
   If iModeDetail = Add Then
      mCArray.Add data
   ElseIf iModeDetail = edit Then
      mCArray.data(grdData.RowIndex(grdData.row), COL.DOH_NO) = data(COL.DOH_NO)
      mCArray.data(grdData.RowIndex(grdData.row), COL.License_Num) = data(COL.License_Num)
      mCArray.data(grdData.RowIndex(grdData.row), COL.OWNER_ORG_CODE) = data(COL.OWNER_ORG_CODE)
      mCArray.data(grdData.RowIndex(grdData.row), COL.OWNER_ORG_NAME) = data(COL.OWNER_ORG_NAME)
      
      mCArray.data(grdData.RowIndex(grdData.row), COL.Reg_Exp_Date) = data(COL.Reg_Exp_Date)
      
   End If
   
   mCGridEx.Rebind
   grdData.row = row
MyCmdSaveList_Click = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdSaveList_Click")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDOH_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS128
   Set frm = New frmEMSS128
   
   Load frm
   frm.Show vbModal
   
   If frm.DOH_NO <> "" Then
   mskDOH.Text = frm.DOH_NO
   txtLicenseNum.Text = ""
   Else
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataEquip Then GoTo BEFORE_EXIT
   
   If mCArray_Equip.ItemCount = 1 Then
      Call FillDataDoh
      OldExpDate = mCArray_Equip(1, EQUIP.Old_Reg_Exp_Date)
   ElseIf mCArray_Equip.ItemCount > 1 Then
      Dim frmLookup As frmEMSS193
      Set frmLookup = New frmEMSS193
      
      frmLookup.setDOH_NO = Trim$(mskDOH.Text)

      Load frmLookup
      frmLookup.Show vbModal
      
      DOHID = frmLookup.getDOH_ID

      If DOHID <> "" Then
         mskDOH.Text = frmLookup.getDOH_NO
         txtLicenseNum.Text = frmLookup.getLICENSE_NUM
         txtORG_Code_Owner.Text = frmLookup.getOWNER_ORG_CODE
         txtORG_Name_Owner.Text = frmLookup.getOWNER_ORG_NAME
         txtORG_Code_Renter.Text = frmLookup.getRENT_ORG_CODE
         txtORG_Name_Renter.Text = frmLookup.getRENT_ORG_NAME
         txtEQ_Status_Code.Text = frmLookup.getEQ_STATUS
         txtEQ_Status_Name.Text = frmLookup.getEQ_STATUS_NAME
         
         OldExpDate = frmLookup.getOLD_REG_EXP_DATE
      End If
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprReg_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not MsgBox(GetMsg(Edit_Data_Confirm, "ปรับปรุงการต่ออายุภาษี"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   FlagApprReg = True
   Appr = True
   Cancel = False

   If Not SaveData Then GoTo BEFORE_EXIT
      
   Call LoadData
   Call FocusGrid
   Call SetControl(False)
   Call SetControlDetail(False)
   
   cmdAdd.Visible = True
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   
   mLock.UnlockUI
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprReg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelReg_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not MsgBox(GetMsg(Edit_Data_Confirm, "ยกเลิกปรับปรุงการต่ออายุภาษี"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   FlagApprReg = True
   Appr = False
   Cancel = True

   If Not SaveData Then GoTo BEFORE_EXIT
      
   Call LoadData
   Call FocusGrid
   Call SetControl(False)
   Call SetControlDetail(False)
   
   iMode = Ready
   iModeDetail = Initial
         
   Call SetMode(Me, iMode)
   Call SetModeDetail(iModeDetail)
      
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelReg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
