VERSION 5.00
Begin VB.Form frmEMSSA01 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7215
   ClientLeft      =   195
   ClientTop       =   2010
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7215
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10283
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1470
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8858
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4275
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdFindMake 
         Caption         =   "..."
         Height          =   315
         Left            =   3660
         TabIndex        =   42
         Top             =   2160
         Width           =   315
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   555
         Left            =   60
         TabIndex        =   31
         Top             =   6060
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   150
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6300
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   150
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3660
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   150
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   150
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
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   9
            Left            =   75
            TabIndex        =   39
            Top             =   210
            Width           =   435
         End
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   10
            Left            =   2955
            TabIndex        =   38
            Top             =   210
            Width           =   645
         End
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Index           =   12
            Left            =   8655
            TabIndex        =   37
            Top             =   210
            Width           =   885
         End
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Index           =   11
            Left            =   5550
            TabIndex        =   36
            Top             =   210
            Width           =   675
         End
      End
      Begin VB.CheckBox chkMatStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   255
         Left            =   2520
         TabIndex        =   30
         Top             =   3990
         Width           =   1215
      End
      Begin VB.CommandButton cmdFindMat 
         Caption         =   "..."
         Height          =   315
         Left            =   4665
         TabIndex        =   28
         Top             =   1080
         Width           =   315
      End
      Begin VB.CommandButton cmdFindUnit 
         Caption         =   "..."
         Height          =   315
         Left            =   3660
         TabIndex        =   26
         Top             =   1800
         Width           =   315
      End
      Begin EMS.SmartTextBox txtMatCode 
         Height          =   315
         Left            =   2520
         TabIndex        =   18
         Top             =   1080
         Width           =   2100
         _ExtentX        =   3704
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
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   315
         Left            =   3660
         TabIndex        =   17
         Top             =   720
         Width           =   315
      End
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Left            =   2520
         TabIndex        =   0
         Top             =   720
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
      Begin EMS.SmartTextBox txtMatName 
         Height          =   315
         Left            =   2520
         TabIndex        =   19
         Top             =   1440
         Width           =   7275
         _ExtentX        =   12832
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
      Begin EMS.SmartTextBox txtMatSize 
         Height          =   315
         Left            =   2520
         TabIndex        =   20
         Top             =   2520
         Width           =   7275
         _ExtentX        =   12832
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
      Begin EMS.SmartTextBox txtUpperLimit 
         Height          =   315
         Left            =   2520
         TabIndex        =   21
         Top             =   2880
         Width           =   1095
         _ExtentX        =   1931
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
         Left            =   2520
         TabIndex        =   22
         Top             =   3600
         Width           =   7275
         _ExtentX        =   12832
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
      Begin EMS.SmartTextBox txtLowerLimit 
         Height          =   315
         Left            =   2520
         TabIndex        =   24
         Top             =   3240
         Width           =   1095
         _ExtentX        =   1931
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
      Begin EMS.SmartTextBox txtUnitCode 
         Height          =   315
         Left            =   2520
         TabIndex        =   25
         Top             =   1800
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Left            =   3990
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   720
         Width           =   5805
         _ExtentX        =   10239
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
      Begin EMS.SmartTextBox txtUnitShortName 
         Height          =   315
         Left            =   3990
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   1800
         Width           =   5805
         _ExtentX        =   10239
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   3990
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   2160
         Width           =   5805
         _ExtentX        =   10239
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
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   2520
         TabIndex        =   43
         Top             =   2160
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
      Begin VB.Label lblMake 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2010
         TabIndex        =   41
         Top             =   2220
         Width           =   300
      End
      Begin VB.Label lblMatLowerSize 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนอย่างต่ำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1320
         TabIndex        =   23
         Top             =   3300
         Width           =   1020
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1875
         TabIndex        =   16
         Top             =   4020
         Width           =   465
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1665
         TabIndex        =   15
         Top             =   3660
         Width           =   675
      End
      Begin VB.Label lblMatUpperSize 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนอย่างสูง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1320
         TabIndex        =   14
         Top             =   2940
         Width           =   1005
      End
      Begin VB.Label lblMatSize 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาด/ลักษณะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1350
         TabIndex        =   13
         Top             =   2580
         Width           =   990
      End
      Begin VB.Label lblUnit 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1695
         TabIndex        =   12
         Top             =   1860
         Width           =   645
      End
      Begin VB.Label lblMatName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อวัสดุสำนักงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1200
         TabIndex        =   11
         Top             =   1500
         Width           =   1140
      End
      Begin VB.Label lblMat 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขวัสดุสำนักงาน"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   750
         TabIndex        =   10
         Top             =   1140
         Width           =   1590
      End
      Begin VB.Label lblMatType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทวัสดุสำนักงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   840
         TabIndex        =   9
         Top             =   780
         Width           =   1500
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10283
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSSA01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA01"
Private Const TITLE_NAME = "ทะเบียนวัสดุสำนักงาน"
Private Const SCREEN_ID = "EMSSA01"

Private mOfficeMatId As String
Private mUnitID As String
Private mMatMakeID As String
Private mOfficeMatTypeID As String

Private MainMode As Enum_ScrMode

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtMatTypeCode, i, , , 2, Align_Center)
   Call SetCtrlProperty(cmdFindMatType, i)
   Call SetSmartTextBoxProperty(txtMatTypeName, i, True)
   
   Call SetSmartTextBoxProperty(txtMatCode, i, , , 20)
   Call SetCtrlProperty(cmdFindMat, i)
   
   Call SetSmartTextBoxProperty(txtMatName, i, , , gMaxLengthName)
   
   Call SetSmartTextBoxProperty(txtUnitCode, i, , , 3)
   Call SetCtrlProperty(cmdFindUnit, i)
   Call SetSmartTextBoxProperty(txtUnitShortName, i, True)
   
   Call SetSmartTextBoxProperty(txtMakeCode, i, , , 5)
   Call SetCtrlProperty(cmdFindMake, i)
   Call SetSmartTextBoxProperty(txtMakeName, i, True)
   
   Call SetSmartTextBoxProperty(txtMatSize, i, , , gMaxLengthName50)
   
   Call SetSmartTextBoxProperty(txtUpperLimit, i, , eNumberHasComma, Align_Right, , FORMAT_6_DIGIT)
   Call SetSmartTextBoxProperty(txtLowerLimit, i, , eNumberHasComma, Align_Right, , FORMAT_6_DIGIT)
   
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(chkMatStatus, i)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

Dim sUnitName As String

   If txtMatTypeCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMatType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMatTypeCode.Visible = True And txtMatTypeCode.Enabled = True Then
         txtMatTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMatTypeData Then
      GoTo BEFORE_EXIT
   End If
   
   If txtMatCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMat.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMatCode.Visible = True And txtMatCode.Enabled = True Then
         txtMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtMatName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMatName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMatName.Visible = True And txtMatName.Enabled = True Then
         txtMatName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtUnitCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblUnit.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtUnitCode.Visible = True And txtUnitCode.Enabled = True Then
         txtUnitCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetUnit(Trim$(txtUnitCode.Text), "", "", mUnitID, , , sUnitName) Then GoTo BEFORE_EXIT

   txtUnitShortName.Text = sUnitName
   
   If mMatMakeID = "" Then
      If txtMakeCode.Text <> "" Then
         If Not GetOfficeMatMake(txtMakeCode, txtMakeName) Then
            mLock.UnlockUI
            If txtMakeCode.Enabled And txtMakeCode.Visible Then
               txtMakeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            mMatMakeID = txtMakeCode.id
         End If
      End If
   Else
      If txtMakeCode.Text = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblMake.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMakeCode.Visible = True And txtMakeCode.Enabled = True Then
            txtMakeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

'   If txtMatSize.Text = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblMatSize.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtMatSize.Visible = True And txtMatSize.Enabled = True Then
'         txtMatSize.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Not txtLowerLimit.Text = "" And Not txtUpperLimit.Text = "" Then
      If val(txtLowerLimit.Text) > val(txtUpperLimit.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Higher, lblMatLowerSize.Caption, lblMatUpperSize.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtLowerLimit.Visible = True And txtLowerLimit.Enabled = True Then
            txtLowerLimit.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case ScrMode
      Case Initial
         txtMatTypeCode.Enabled = False
         cmdFindMatType.Enabled = False
         
         txtMatCode.Enabled = True
         cmdFindMat.Enabled = cBoolTag(cmdSearch.tag)
         
         txtMatName.Enabled = False
         
         txtUnitCode.Enabled = False
         cmdFindUnit.Enabled = False
         
         txtMakeCode.Enabled = False
         cmdFindMake.Enabled = False
         
         txtMatSize.Enabled = False
         
         txtUpperLimit.Enabled = False
         txtLowerLimit.Enabled = False
         
         txtRemark.Enabled = False
         chkMatStatus.Enabled = False
                  
      Case Ready
         txtMatTypeCode.Enabled = False
         cmdFindMatType.Enabled = False
         
         txtMatCode.Enabled = True
         cmdFindMat.Enabled = cBoolTag(cmdSearch.tag)
         
         txtMatName.Enabled = False
         
         txtUnitCode.Enabled = False
         cmdFindUnit.Enabled = False
         
         txtMakeCode.Enabled = False
         cmdFindMake.Enabled = False
         
         txtMatSize.Enabled = False
         
         txtUpperLimit.Enabled = False
         txtLowerLimit.Enabled = False
         
         txtRemark.Enabled = False
         chkMatStatus.Enabled = False
         
         mLock.UnlockUI
         If txtMatCode.Visible And txtMatCode.Enabled Then
            txtMatCode.SetFocus
         End If
         
      Case Add
         txtMatTypeCode.Enabled = True
         cmdFindMatType.Enabled = True
         
         txtMatCode.Enabled = True
         cmdFindMat.Enabled = False
         
         txtMatName.Enabled = True
         
         txtUnitCode.Enabled = True
         cmdFindUnit.Enabled = True
         
         txtMakeCode.Enabled = True
         cmdFindMake.Enabled = True
         
         txtMatSize.Enabled = True
         
         txtUpperLimit.Enabled = True
         txtLowerLimit.Enabled = True
         
         txtRemark.Enabled = True
         chkMatStatus.Enabled = True
         
         mLock.UnlockUI
         If txtMatTypeCode.Visible And txtMatTypeCode.Enabled Then
            txtMatTypeCode.SetFocus
         End If
         
      Case Edit
         txtMatTypeCode.Enabled = True
         cmdFindMatType.Enabled = True
         
         txtMatCode.Enabled = True
         cmdFindMat.Enabled = False
         
         txtMatName.Enabled = True
         
         txtUnitCode.Enabled = True
         cmdFindUnit.Enabled = True
         
         txtMakeCode.Enabled = True
         cmdFindMake.Enabled = True
         
         txtMatSize.Enabled = True
         
         txtUpperLimit.Enabled = True
         txtLowerLimit.Enabled = True
         
         txtRemark.Enabled = True
         chkMatStatus.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional ExceptCode As Boolean, Optional ExceptID As Boolean)
On Error GoTo ErrHandle

   txtMatTypeCode.Text = ""
   txtMatTypeName.Text = ""

   mOfficeMatId = ""
   
   If Not ExceptCode Then
      txtMatCode.Text = ""
   End If
   
   txtMatName.Text = ""
   
   txtMakeCode.Text = ""
   txtMakeCode.id = ""
   mMatMakeID = ""
   txtMakeName.Text = ""
   
   txtUnitCode.Text = ""
   txtUnitShortName.Text = ""
   
   txtMatSize.Text = ""
   
   txtUpperLimit.Text = ""
   txtLowerLimit.Text = ""
   
   txtRemark.Text = ""
   
   chkMatStatus.value = 0
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function GetMatTypeData() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

GetMatTypeData = False

   sServiceName = "E10_GetOfficeMatType"
      
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE", Trim$(txtMatTypeCode.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   txtMatTypeCode.Text = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE_CODE")
   txtMatTypeName.Text = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE_NAME")
   mOfficeMatTypeID = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE_ID")

GetMatTypeData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMatTypeData")
   Err.Raise gErrhandler.LastErrNo, "GetMatTypeData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
GetData = False

Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim frmOM As frmACCL004
Dim colOM As Collection
Dim clsOffMat As clsOfficeMat
Dim clsOM As clsOfficeMat
Dim i As Integer
Dim RowCount As Integer
Dim cls As clsPipeData

   sServiceName = "E10_GetOfficeMat"
      
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If mOfficeMatId <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", mOfficeMatId) Then GoTo BEFORE_EXIT
   Else
      If Not Trim$(txtMatCode.Text) = "" Then
         If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", Trim$(txtMatCode.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set colOM = New Collection
   Set cls = New clsPipeData
   
   With cls
      Call .init(gSaSc, ColumnPipe, RowCount, Enum_OffMatInvData.C_COUNT, lngSout)
      
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_SIZE, "OFFICE_MAT_SIZE")
      Call .SetValue(Enum_OffMatInvData.C_UPPER_LIMIT, "UPPER_LIMIT")
      Call .SetValue(Enum_OffMatInvData.C_LOWER_LIMIT, "LOWER_LIMIT")
      Call .SetValue(Enum_OffMatInvData.C_REMARK, "REMARK")
      Call .SetValue(Enum_OffMatInvData.C_STATUS, "STATUS")
      Call .SetValue(Enum_OffMatInvData.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(Enum_OffMatInvData.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(Enum_OffMatInvData.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(Enum_OffMatInvData.C_UPDATE_DATETIME, "UPDATE_DATETIME")
      
      For i = 0 To RowCount - 1
         Set clsOffMat = New clsOfficeMat
         
         clsOffMat.P_OFFICE_MAT_ID = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_ID)
         clsOffMat.P_OFFICE_MAT_CODE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_CODE)
         clsOffMat.P_OFFICE_MAT_NAME = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_NAME)
         clsOffMat.P_OFFICE_MAT_TYPE_ID = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_ID)
         clsOffMat.P_OFFICE_MAT_TYPE_CODE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_CODE)
         clsOffMat.P_OFFICE_MAT_TYPE_NAME = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_NAME)
         clsOffMat.P_UNIT_ID = .GetValue(Enum_OffMatInvData.C_UNIT_ID)
         clsOffMat.P_UNIT_CODE = .GetValue(Enum_OffMatInvData.C_UNIT_CODE)
         clsOffMat.P_UNIT_SHORT_NAME = .GetValue(Enum_OffMatInvData.C_UNIT_SHORT_NAME)
         clsOffMat.P_UNIT_NAME = .GetValue(Enum_OffMatInvData.C_UNIT_NAME)
         clsOffMat.P_OFFICE_MAT_MAKE_ID = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_ID)
         clsOffMat.P_OFFICE_MAT_MAKE_CODE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_CODE)
         clsOffMat.P_OFFICE_MAT_MAKE_NAME = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_NAME)
         clsOffMat.P_OFFICE_MAT_SIZE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_SIZE)
         clsOffMat.P_UPPER_LIMIT = .GetValue(Enum_OffMatInvData.C_UPPER_LIMIT)
         clsOffMat.P_LOWER_LIMIT = .GetValue(Enum_OffMatInvData.C_LOWER_LIMIT)
         clsOffMat.P_REMARK = .GetValue(Enum_OffMatInvData.C_REMARK)
         clsOffMat.P_STATUS = .GetValue(Enum_OffMatInvData.C_STATUS)
         clsOffMat.P_CREATE_USER = .GetValue(Enum_OffMatInvData.C_CREATE_USER)
         clsOffMat.P_CREATE_DATETIME = .GetValue(Enum_OffMatInvData.C_CREATE_DATETIME)
         clsOffMat.P_UPDATE_USER = .GetValue(Enum_OffMatInvData.C_UPDATE_USER)
         clsOffMat.P_UPDATE_DATETIME = .GetValue(Enum_OffMatInvData.C_UPDATE_DATETIME)

         colOM.Add clsOffMat
      Next i
   End With
   
   If colOM.count > 1 Then
      Set frmOM = New frmACCL004
      
      frmOM.ShowDataFromColClsOM = True
      frmOM.ColOfClsOM = colOM
      Load frmOM
      Call CenterForm(frmOM)
      frmOM.Show vbModal
      
      If Not frmOM.P_SELECTED Then
         GoTo BEFORE_EXIT
      End If
      
      Set clsOM = frmOM.P_CLS_OFFICE_MAT
   ElseIf colOM.count = 1 Then
      Set clsOM = colOM.Item(1)
   Else
      Set clsOM = New clsOfficeMat
   End If
   
   txtMatCode.Text = clsOM.P_OFFICE_MAT_CODE

   mOfficeMatId = clsOM.P_OFFICE_MAT_ID
   mUnitID = clsOM.P_UNIT_ID
   mOfficeMatTypeID = clsOM.P_OFFICE_MAT_TYPE_ID
   
   txtMatTypeCode.Text = clsOM.P_OFFICE_MAT_TYPE_CODE
   txtMatTypeName.Text = clsOM.P_OFFICE_MAT_TYPE_NAME

   txtMatName.Text = clsOM.P_OFFICE_MAT_NAME
     
   txtUnitCode.Text = clsOM.P_UNIT_CODE
   txtUnitShortName.Text = clsOM.P_UNIT_SHORT_NAME
   
   txtMakeCode.id = clsOM.P_OFFICE_MAT_MAKE_ID
   txtMakeCode.Text = clsOM.P_OFFICE_MAT_MAKE_CODE
   txtMakeName.Text = clsOM.P_OFFICE_MAT_MAKE_NAME
   mMatMakeID = txtMakeCode.id
   
   txtMatSize.Text = clsOM.P_OFFICE_MAT_SIZE
   
   txtUpperLimit.Text = clsOM.P_UPPER_LIMIT
   txtLowerLimit.Text = clsOM.P_LOWER_LIMIT
   
   txtRemark.Text = clsOM.P_REMARK
   
   chkMatStatus.value = GetCondition(clsOM.P_STATUS, "Y", "N", 1, 0)

   txtCreateUser.Text = clsOM.P_CREATE_USER
   txtCreateDate.Text = ThaiDate(clsOM.P_CREATE_DATETIME)
   txtUpdateUser.Text = clsOM.P_UPDATE_USER
   txtUpdateDate.Text = ThaiDate(clsOM.P_UPDATE_DATETIME)
   
GetData = True
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   If Not clsOffMat Is Nothing Then Set clsOffMat = Nothing
   If Not clsOM Is Nothing Then Set clsOM = Nothing
   If Not colOM Is Nothing Then Set colOM = Nothing
   If Not frmOM Is Nothing Then Set frmOM = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
DeleteData = False

Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

   sServiceName = "E10_DelOfficeMat"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", mOfficeMatId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String
InsertData = False

Dim sUnitID As String

   sServiceName = "E10_InsOfficeMat"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", Trim$(txtMatCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_NAME", Trim$(txtMatName.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_ID", mOfficeMatTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "UNIT_ID", mUnitID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_MAKE_ID", mMatMakeID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_SIZE", Trim$(txtMatSize.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LOWER_LIMIT", UnFormat_Number(txtLowerLimit.Text, 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "UPPER_LIMIT", UnFormat_Number(txtUpperLimit.Text, 0)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", GetCondition(chkMatStatus.value, 1, 0, "Y", "N")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mOfficeMatId = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_ID")
   
InsertData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String
Dim sUnitID As String
UpdateData = False

   sServiceName = "E10_UpdOfficeMat"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", mOfficeMatId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", Trim$(txtMatCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_NAME", Trim$(txtMatName.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_ID", mOfficeMatTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "UNIT_ID", mUnitID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_MAKE_ID", mMatMakeID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_SIZE", Trim$(txtMatSize.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LOWER_LIMIT", UnFormat_Number(txtLowerLimit.Text, 0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "UPPER_LIMIT", UnFormat_Number(txtUpperLimit.Text, 0)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", GetCondition(chkMatStatus.value, 1, 0, "Y", "N")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout, , , , True) Then GoTo BEFORE_EXIT
   
UpdateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Sub OnSearchClick()
On Error GoTo ErrHandle
Dim frm As frmACCL004
Set frm = New frmACCL004

   Load frm
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      mOfficeMatId = frm.P_OFFICE_MAT_ID
      If GetData Then
         MainMode = Ready
      Else
         MainMode = Initial
      End If
          
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      
   End If

   Unload frm
   Set frm = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnSearchClick")
   Err.Raise gErrhandler.LastErrNo, "OnSearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Add
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   Call ClearField
   
   chkMatStatus.value = 1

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

   If MainMode = Add Then
      Call ClearField
      MainMode = Initial
   ElseIf MainMode = Edit Then
      If Not GetData Then
         MainMode = Initial
      Else
         MainMode = Ready
      End If
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   mLock.UnlockUI
   If txtMatCode.Visible And txtMatCode.Enabled Then
      txtMatCode.SetFocus
   End If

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
      
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   MainMode = Edit
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   If txtMatTypeCode.Visible And txtMatTypeCode.Enabled Then
      mLock.UnlockUI
      txtMatTypeCode.SetFocus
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call DoExit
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

Private Sub cmdFindMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnClickMatMake(txtMakeCode, txtMakeName)
   mMatMakeID = txtMakeCode.id

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindMat_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnSearchClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindMat_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnFindUnit()
On Error GoTo ErrHandle

Dim frm As frmUnit
Set frm = New frmUnit

   frm.Show vbModal
   
   If frm.Choose Then
      txtUnitCode.Text = frm.UnitCode
      txtUnitShortName.Text = frm.UnitName
      mUnitID = frm.UnitID
   End If

Set frm = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnFindUnit")
   Err.Raise gErrhandler.LastErrNo, "OnFindUnit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFindMatType_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSSA04
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSSA04

   frm.Show vbModal
   If frm.P_SELECTED Then
      txtMatTypeCode.Text = frm.P_MAT_TYPE_CODE
      txtMatTypeName.Text = frm.P_MAT_TYPE_NAME
      mOfficeMatTypeID = frm.P_MAT_TYPE_ID
   End If

Set frm = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindMatType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindUnit_Click()
On Error GoTo ErrHandle

   Call OnFindUnit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindUnit_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT

   If MainMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf MainMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   'Call ClearField(, True)
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnSearchClick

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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSMA01 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtMakeCode.id = ""
   txtMakeName.Text = ""
   mMatMakeID = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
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

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtMakeCode.Text, lblMake.Caption, 1, 5, True, False) Then
      mLock.UnlockUI
      If txtMakeCode.Enabled And txtMakeCode.Visible Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOfficeMatMake(txtMakeCode, txtMakeName) Then
      mLock.UnlockUI
      If txtMakeCode.Enabled And txtMakeCode.Visible Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      mMatMakeID = txtMakeCode.id
   End If
   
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

Private Sub txtMatCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MainMode = Add Or MainMode = Edit Then GoTo BEFORE_EXIT
   
   Call ClearField(True)
   MainMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If MainMode = Add Or MainMode = Edit Then GoTo BEFORE_EXIT
   If Trim$(txtMatCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMat.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMatCode.Visible = True And txtMatCode.Enabled = True Then
         txtMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetData Then
      mLock.UnlockUI
      If txtMatCode.Visible = True And txtMatCode.Enabled = True Then
         txtMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatTypeCode_Change()
On Error GoTo ErrHandle

   txtMatTypeName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If txtMatTypeCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMatType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMatTypeCode.Visible = True And txtMatTypeCode.Enabled = True Then
         txtMatTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtMatTypeCode.Text, lblMatType.Caption, 2, 2) Then
      mLock.UnlockUI
      If txtMatTypeCode.Visible And txtMatTypeCode.Enabled Then
         txtMatTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMatTypeData Then
      mLock.UnlockUI
      If txtMatTypeCode.Visible And txtMatTypeCode.Enabled Then
         txtMatTypeCode.SetFocus
      End If
      
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitCode_Change()
On Error GoTo ErrHandle

   txtUnitShortName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnitCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnitCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sUnitName As String

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If txtUnitCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblUnit.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtUnitCode.Visible = True And txtUnitCode.Enabled = True Then
         txtUnitCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetUnit(txtUnitCode.Text, "", "", mUnitID, , , sUnitName) Then GoTo BEFORE_EXIT

   txtUnitShortName.Text = sUnitName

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
