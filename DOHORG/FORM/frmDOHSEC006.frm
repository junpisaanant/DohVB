VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmDOHSEC006 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "จัดการผู้ใช้"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "Reset รหัสผ่านจากไฟล์"
      Height          =   360
      Index           =   7
      Left            =   5595
      MaskColor       =   &H80000012&
      TabIndex        =   21
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1935
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "สอบถาม"
      Enabled         =   0   'False
      Height          =   360
      Index           =   6
      Left            =   9300
      MaskColor       =   &H80000012&
      TabIndex        =   20
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "นำเข้าจากไฟล์"
      Enabled         =   0   'False
      Height          =   360
      Index           =   4
      Left            =   7635
      MaskColor       =   &H80000012&
      TabIndex        =   16
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1575
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   390
      Top             =   6075
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "Text (*.txt)|*.txt|All file (*.*)|*.*"
   End
   Begin SmartUI.SUIFrame frmUser 
      Height          =   2145
      Left            =   90
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   5460
      Width           =   11685
      _ExtentX        =   20611
      _ExtentY        =   3784
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "รายละเอียด"
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   0
      bordercolor2    =   16777215
      bordercolor3    =   16777215
      backcolor       =   16777215
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   0
         Left            =   7245
         TabIndex        =   2
         Top             =   1710
         Visible         =   0   'False
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ID "
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   1
         Left            =   420
         TabIndex        =   3
         Top             =   270
         Width           =   3165
         _ExtentX        =   5583
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ชื่อผู้ใช้ :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   12648447
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   2
         Left            =   6750
         TabIndex        =   4
         Top             =   270
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "600"
         caption         =   "สถานะ :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   3
         Left            =   420
         TabIndex        =   5
         Top             =   615
         Width           =   3165
         _ExtentX        =   5583
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ชื่อ :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   4
         Left            =   3510
         TabIndex        =   6
         Top             =   615
         Width           =   4650
         _ExtentX        =   8202
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "600"
         caption         =   "สกุล :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   5
         Left            =   420
         TabIndex        =   7
         Top             =   960
         Width           =   7740
         _ExtentX        =   13653
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "หมายเหตุ :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   6
         Left            =   420
         TabIndex        =   8
         Top             =   1305
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ผู้สร้าง :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   7
         Left            =   3645
         TabIndex        =   9
         Top             =   1305
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "วันที่สร้าง :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   8
         Left            =   420
         TabIndex        =   10
         Top             =   1650
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ผู้แก้ไข :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   9
         Left            =   3645
         TabIndex        =   11
         Top             =   1650
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "วันที่แก้ไข :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Index           =   5
      Left            =   10575
      MaskColor       =   &H80000012&
      TabIndex        =   17
      Top             =   7700
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "Reset รหัสผ่าน"
      Enabled         =   0   'False
      Height          =   360
      Index           =   3
      Left            =   3915
      MaskColor       =   &H80000012&
      TabIndex        =   15
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1575
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "ลบ"
      Enabled         =   0   'False
      Height          =   360
      Index           =   2
      Left            =   2640
      MaskColor       =   &H80000012&
      TabIndex        =   14
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "แก้ไข"
      Enabled         =   0   'False
      Height          =   360
      Index           =   1
      Left            =   1365
      MaskColor       =   &H80000012&
      TabIndex        =   13
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "เพิ่ม"
      Enabled         =   0   'False
      Height          =   360
      Index           =   0
      Left            =   105
      MaskColor       =   &H80000012&
      TabIndex        =   12
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4575
      Left            =   90
      TabIndex        =   1
      Top             =   825
      Width           =   11685
      _ExtentX        =   20611
      _ExtentY        =   8070
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmDOHSEC006.frx":0000
      Column(2)       =   "frmDOHSEC006.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC006.frx":016C
      FormatStyle(2)  =   "frmDOHSEC006.frx":0228
      FormatStyle(3)  =   "frmDOHSEC006.frx":0384
      FormatStyle(4)  =   "frmDOHSEC006.frx":0434
      FormatStyle(5)  =   "frmDOHSEC006.frx":04E8
      FormatStyle(6)  =   "frmDOHSEC006.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC006.frx":0678
   End
   Begin DOHORG.ucrLookupOrg usrOrg 
      Height          =   375
      Left            =   540
      TabIndex        =   0
      Top             =   180
      Width           =   6900
      _ExtentX        =   12171
      _ExtentY        =   661
      clr_bk          =   16777215
      clr_cap         =   16711680
      caption         =   "หน่วยงาน :"
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "รายชื่อผู้ใช้"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   0
      Left            =   930
      TabIndex        =   18
      Top             =   585
      Width           =   1410
   End
End
Attribute VB_Name = "frmDOHSEC006"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmDOHSEC006"
Private Const OBJECT_CODE = "ORGS003"

Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grdex As CGridEX
Attribute m_grdex.VB_VarHelpID = -1
Private m_sOrgID As String
Private m_sOrgCode  As String
Private m_lCurRow As Long
Private m_USER_ID As String


Private Const CN_USER_ID = 0
Private Const CN_USER_NAME = 1
Private Const CN_FIRSTNAME = 2
Private Const CN_LASTNAME = 3
Private Const CN_STATUS = 4
Private Const CN_REMARK = 5
Private Const CN_CREATE_USER = 6
Private Const CN_CREATE_DATETIME = 7
Private Const CN_UPDATE_USER = 8
Private Const CN_UPDATE_DATETIME = 9
Private Const CN_COL_COUNT = 10

Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property


Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   
   Assign_Permission = False
         
   'Prepair service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_GetPermission", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Debug.Print g_SASC.GetValue("SERVICE_CODE", i)
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         Case "ADD"
            cmdTaskbar(0).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(0).Enabled = cmdTaskbar(0).Tag
                        
         Case "EDIT"
            cmdTaskbar(1).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(1).Enabled = cmdTaskbar(1).Tag
            
            
         Case "DELETE"
            cmdTaskbar(2).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(2).Enabled = cmdTaskbar(2).Tag
            
            
         Case "SET-PWD" 'เปลี่ยนชื่อ
            cmdTaskbar(3).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(3).Enabled = cmdTaskbar(3).Tag
            
            
         Case "IMPORT"
            cmdTaskbar(4).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(4).Enabled = cmdTaskbar(4).Tag
            
         Case "SEARCH"
            cmdTaskbar(6).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(6).Enabled = cmdTaskbar(6).Tag
            
      End Select
   Next i
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function




Private Sub Refresh_Detail()
On Error GoTo ErrHandle
   m_lCurRow = GridEX1.RowIndex(GridEX1.Row)
   If m_lCurRow <= 0 Then
      m_USER_ID = ""
      txtUser(0).Text = ""
      txtUser(1).Text = ""
      txtUser(2).Text = ""
      txtUser(3).Text = ""
      txtUser(4).Text = ""
      txtUser(5).Text = ""
      txtUser(6).Text = ""
      txtUser(7).Text = ""
      txtUser(8).Text = ""
      txtUser(9).Text = ""
      Exit Sub
   End If
   m_USER_ID = m_arr(m_lCurRow, CN_USER_ID)
   txtUser(0).Text = m_arr(m_lCurRow, CN_USER_ID)
   txtUser(1).Text = m_arr(m_lCurRow, CN_USER_NAME)
   txtUser(2).Text = IIf(m_arr(m_lCurRow, CN_STATUS) = CODE_STATUS_E, DESC_STATUS_E, DESC_STATUS_D)
   txtUser(3).Text = m_arr(m_lCurRow, CN_FIRSTNAME)
   txtUser(4).Text = m_arr(m_lCurRow, CN_LASTNAME)
   txtUser(5).Text = m_arr(m_lCurRow, CN_REMARK)
   txtUser(6).Text = m_arr(m_lCurRow, CN_CREATE_USER)
   txtUser(7).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_CREATE_DATETIME), True, , False)
   txtUser(8).Text = m_arr(m_lCurRow, CN_UPDATE_USER)
   txtUser(9).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_UPDATE_DATETIME), True, , False)
   
   If m_USER_ID = "1" Then 'ADMIN
      cmdTaskbar(1).Enabled = False 'Edit
      cmdTaskbar(2).Enabled = False 'Delete
      If g_UserInfo.UserID = m_USER_ID Then
         cmdTaskbar(3).Enabled = cmdTaskbar(3).Tag 'Reset password
      Else
         cmdTaskbar(3).Enabled = False 'Reset password
      End If
   Else
      cmdTaskbar(1).Enabled = cmdTaskbar(1).Tag 'Edit
      cmdTaskbar(2).Enabled = cmdTaskbar(2).Tag 'Delete
      cmdTaskbar(3).Enabled = cmdTaskbar(3).Tag 'Reset password
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_Detail")
   Err.Raise gErrhandler.LastErrNo, "Refresh_Detail", gErrhandler.LastErrMsg
End Sub


Private Sub ORG_InsUser()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim bRet As Boolean
   Dim frm As frmDOHSEC006_2
   Dim UserName As String
   Dim Password As String
   Dim FirstName  As String
   Dim LastName As String
   Dim Remark As String
   Dim retcode As Long
   
   'Get user keyin
   If Len(m_sOrgID) = 0 Then
      ShowMsg MSG_ORG_ERR_0003, vbInformation, g_SASC.fmtDBErrMsg
      mLock.UnlockUI
      usrOrg.SetFocus
      Exit Sub
   End If
   
   Set frm = New frmDOHSEC006_2
   frm.OrgID = m_sOrgID
   frm.Mode = ifAddNew
   Load frm
   Do
      frm.Show vbModal
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
      
      UserName = Trim$(frm.txtUser(0).Text)
      Password = Trim$(frm.txtUser(1).Text)
      FirstName = Trim$(frm.txtUser(2).Text)
      LastName = Trim$(frm.txtUser(3).Text)
      Remark = Trim$(frm.txtUser(4).Text)
      
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("RECORD_COUNT", "1", ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_ID", m_sOrgID, ErrMsg, 0) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("NEW_USER_NAME", UserName, ErrMsg, 0) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_PASSWORD", Password, ErrMsg, 0) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FIRSTNAME", FirstName, ErrMsg, 0) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("LASTNAME", LastName, ErrMsg, 0) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", Remark, ErrMsg, 0) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("STATUS", "Y", ErrMsg, 0) Then GoTo DISPLAY_LOOP_ERR
      
      'Call service
      bRet = SASC_CallService("ORG_InsUser", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   m_USER_ID = g_SASC.GetValue("USER_ID", 0)
   'Refresh Grid
   If Not ORG_LstUser(m_sOrgID, ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
      
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_InsUser")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "ORG_InsUser", gErrhandler.LastErrMsg
End Sub

Private Function User_Import(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim Data As Variant
   Dim fs As FileSystemObject
   Dim hText As TextStream
   Dim dic As Dictionary
   Dim s As String
   Dim n As Long, i As Long
   Dim DefaultPass As String
   Dim tmp As CgrdArray
   
   'Get user keyin
   User_Import = False
      
   CommonDialog1.CancelError = True
   CommonDialog1.FileName = ""
   On Error Resume Next
   Err.Clear
   CommonDialog1.ShowOpen
   
   
   
   If Err.Number > 0 Then Exit Function
      
   On Error GoTo ErrHandle
   'Get default property
   DefaultPass = ""
   If Not Get_Common_Property("DEFAULT_PASSWORD", DefaultPass, ErrMsg) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   
   'Get Oganization List
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo EXIT_FUNC1
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo EXIT_FUNC1
   If Not SASC_AddValue("STATUS", CODE_ORG_STATUS_E, ErrMsg) Then GoTo EXIT_FUNC1
   If Not SASC_AddValue("ORG_INT_TYPE", "I", ErrMsg) Then GoTo EXIT_FUNC1
   'Call service
   If Not SASC_CallService("ORG_LstOrg", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   Set dic = CreateObject("Scripting.Dictionary")
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      s = g_SASC.GetValue("ORG_CODE", i) & g_SASC.GetValue("ORG_SUBCODE", i)
      dic.Add s, g_SASC.GetValue("ORG_ID", i)
   Next i
   
   Set fs = CreateObject("Scripting.FileSystemObject")
   Set hText = fs.OpenTextFile(CommonDialog1.FileName, ForReading)
   n = 0
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo EXIT_FUNC1
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo EXIT_FUNC1
   Set tmp = New CgrdArray
   tmp.Init 1
   While Not (hText.AtEndOfStream)
      s = Trim(hText.ReadLine)
      If (Mid$(s, 1, 1) <> "#") And (Len(s) > 0) Then
         'ORG_CODE|USER_NAME|PASSWORD|FIRSTNAME|LASTNAME
         Data = Split(s, "|")
         tmp.AddEx (s)
         If UBound(Data) < 4 Then
            ErrMsg = MSG_ORG_ERR_0006 & vbCrLf & "ORG_CODE|USER_NAME|PASSWORD|FIRSTNAME|LASTNAME"
            hText.Close
            Exit Function
         End If
         'Validate Org
         If Not dic.Exists(Data(0)) Then
            ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0062, "รหัสหน่วยงาน") & vbCrLf & s
            GoTo EXIT_FUNC1
         End If
         'Validate User
         If Len(Data(1)) = 0 Then
            ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0053, "ผู้ใช้") & vbCrLf & s
            GoTo EXIT_FUNC1
         ElseIf Not Validate_User(Data(1), ErrMsg) Then
            ErrMsg = ErrMsg & vbCrLf & s
            GoTo EXIT_FUNC1
         End If
         'Validate Password
         If Len(Data(2)) = 0 Then
            Data(2) = IIf(Len(DefaultPass) = 0, Data(1), DefaultPass)
         ElseIf Not Validate_Password(Data(2), ErrMsg) Then
            ErrMsg = ErrMsg & vbCrLf & s
            GoTo EXIT_FUNC1
         End If
         'FirstName
         If Not Validate_Range(Data(3), 3, 100, "ชื่อ ", ErrMsg) Then
            ErrMsg = ErrMsg & vbCrLf & s
            GoTo EXIT_FUNC1
         End If
         'LastName
         If Not Validate_Range(Data(4), 3, 100, "สกุล", ErrMsg) Then
            ErrMsg = ErrMsg & vbCrLf & s
            GoTo EXIT_FUNC1
         End If
   
         If Not SASC_AddValue("ORG_ID", dic(Data(0)), ErrMsg, n) Then GoTo EXIT_FUNC1
         If Not SASC_AddValue("NEW_USER_NAME", CStr(Data(1)), ErrMsg, n) Then GoTo EXIT_FUNC1
         If Not SASC_AddValue("USER_PASSWORD", CStr(Data(2)), ErrMsg, n) Then GoTo EXIT_FUNC1
         If Not SASC_AddValue("FIRSTNAME", CStr(Data(3)), ErrMsg, n) Then GoTo EXIT_FUNC1
         If Not SASC_AddValue("LASTNAME", CStr(Data(4)), ErrMsg, n) Then GoTo EXIT_FUNC1
         If Not SASC_AddValue("REMARK", "", ErrMsg, n) Then GoTo EXIT_FUNC1
         If Not SASC_AddValue("STATUS", "Y", ErrMsg, n) Then GoTo EXIT_FUNC1
         
         n = n + 1
      End If
   Wend
   If Not SASC_AddValue("RECORD_COUNT", CStr(n), ErrMsg) Then GoTo EXIT_FUNC1
   hText.Close
   Set hText = Nothing
   Set fs = Nothing
   
   If n = 0 Then
      dic.RemoveAll
      Set dic = Nothing
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0062, "ผู้ใช้")
      Exit Function
   End If
      
   'Call service
   If Not SASC_CallService("ORG_InsUser", ErrMsg, g_lTOTrans) Then
      Exit Function
   End If
   
   'Get result
   If Not SASC_RetOK(ErrMsg) Then
      s = g_SASC.GetValue("ERROR_LINE")
      If Len(s) > 0 Then
         ErrMsg = ErrMsg & vbCrLf & ERR_FormatMsg(MSG_ORG_ERR_0051, s)
         ErrMsg = ErrMsg & vbCrLf & tmp(val(s), 0)
      End If
      Exit Function
   End If
   
'   If g_SASC.ReturnCode <> rcOK Then
'      If g_SASC.ReturnCode = rcDB_unique_constraint Then
'         ErrMsg = MSG_ORG_ERR_0045
'      Else
'         ErrMsg = g_SASC.fmtErrMsg
'      End If
'      s = g_SASC.GetValue("ERROR_LINE")
'      If Len(s) > 0 Then
'         ErrMsg = ErrMsg & vbCrLf & ERR_FormatMsg(MSG_ORG_ERR_0051, s)
'         ErrMsg = ErrMsg & vbCrLf & tmp(val(s), 0)
'      End If
'      Exit Function
'   End If
   
   'Refresh Grid
   If Not ORG_LstUser(m_sOrgID, ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
         
   User_Import = True
BEFORE_EXIT:
   Exit Function
   
EXIT_FUNC1:
   If Not dic Is Nothing Then
      dic.RemoveAll
      Set dic = Nothing
   End If
   Set fs = Nothing
   If Not (hText Is Nothing) Then
      hText.Close
      Set hText = Nothing
   End If
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "User_Import")
   If Not dic Is Nothing Then
      dic.RemoveAll
      Set dic = Nothing
   End If
   Set fs = Nothing
   If Not (hText Is Nothing) Then
      hText.Close
      Set hText = Nothing
   End If
   Err.Raise gErrhandler.LastErrNo, "User_Import", gErrhandler.LastErrMsg
End Function

Private Function User_ImportPwd(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim Data As Variant
   Dim DataID() As String
   Dim DataName() As String
   Dim DataPwd() As String
   Dim fs As FileSystemObject
   Dim hText As TextStream
   Dim dic As Dictionary
   Dim s As String
   Dim n As Long, i As Long
   Dim tmp As CgrdArray
   Dim usrID As String
   Dim usrName As String
   Dim usrPwd As String
   
   'Get user keyin
   User_ImportPwd = False
      
   CommonDialog1.CancelError = True
   CommonDialog1.FileName = ""
   On Error Resume Next
   Err.Clear
   CommonDialog1.ShowOpen
   
   If Err.Number > 0 Then Exit Function
   On Error GoTo ErrHandle
   
   'Get Oganization List
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo EXIT_FUNC1
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo EXIT_FUNC1
   If Not SASC_AddValue("STATUS", CODE_ORG_STATUS_E, ErrMsg) Then GoTo EXIT_FUNC1
   If Not SASC_AddValue("ORG_INT_TYPE", "I", ErrMsg) Then GoTo EXIT_FUNC1
   'Call service
   If Not SASC_CallService("ORG_LstOrg", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   Set dic = CreateObject("Scripting.Dictionary")
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      s = g_SASC.GetValue("ORG_CODE", i) & g_SASC.GetValue("ORG_SUBCODE", i)
      dic.Add s, g_SASC.GetValue("ORG_ID", i)
   Next i
   
   Set fs = CreateObject("Scripting.FileSystemObject")
   Set hText = fs.OpenTextFile(CommonDialog1.FileName, ForReading)
   n = 0
   
   Set tmp = New CgrdArray
   tmp.Init 1
   While Not (hText.AtEndOfStream)
      s = Trim(hText.ReadLine)
      If (Mid$(s, 1, 1) <> "#") And (Len(s) > 0) Then
         'USER_NAME|PASSWORD
         Data = Split(s, "|")
         tmp.AddEx (s)
         If UBound(Data) < 1 Then
            ErrMsg = "รูปแบบของข้อมูลแถวที่ " & n + 1 & " ไม่ถูกต้อง" & vbCrLf & "USER_NAME|PASSWORD"
            hText.Close
            Exit Function
         End If
         'Validate User
         If Len(Data(0)) = 0 Then
            ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0053, "ผู้ใช้ แถวที่ " & n + 1) & vbCrLf & "' " & s & " '"
            GoTo EXIT_FUNC1
         ElseIf Not Validate_User(Data(0), ErrMsg) Then
            ErrMsg = ErrMsg & vbCrLf & s
            GoTo EXIT_FUNC1
         End If
         'Validate Password
         If Len(Data(1)) = 0 Then
            ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0053, "รหัสผ่าน แถวที่ " & n + 1) & vbCrLf & "' " & s & " '"
            GoTo EXIT_FUNC1
         ElseIf Not Validate_Password(Data(1), ErrMsg) Then
            ErrMsg = ErrMsg & vbCrLf & s
            GoTo EXIT_FUNC1
         End If

         Dim user_id As String
         If Not GetUserID(Data(0), user_id, ErrMsg) Then
            GoTo EXIT_FUNC1
         End If
         
         usrID = usrID & user_id & "|"
         usrName = usrName & Data(0) & "|"
         usrPwd = usrPwd & Data(1) & "|"
              
         n = n + 1
      End If
   Wend
   
   hText.Close
   Set hText = Nothing
   Set fs = Nothing
   
   If n = 0 Then
      dic.RemoveAll
      Set dic = Nothing
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0062, "ผู้ใช้")
      Exit Function
   End If
      
   'Call service
   DataID = Split(usrID, "|")
   DataName = Split(usrName, "|")
   DataPwd = Split(usrPwd, "|")

   For i = 0 To n - 1
      If Not User_ResetPassImp(DataID(i), DataName(i), DataPwd(i), ErrMsg) Then
        Exit Function
      End If
   Next i
   
   User_ImportPwd = True
BEFORE_EXIT:
   Exit Function
   
EXIT_FUNC1:
   If Not dic Is Nothing Then
      dic.RemoveAll
      Set dic = Nothing
   End If
   Set fs = Nothing
   If Not (hText Is Nothing) Then
      hText.Close
      Set hText = Nothing
   End If
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "User_ImportPwd")
   If Not dic Is Nothing Then
      dic.RemoveAll
      Set dic = Nothing
   End If
   Set fs = Nothing
   If Not (hText Is Nothing) Then
      hText.Close
      Set hText = Nothing
   End If
   Err.Raise gErrhandler.LastErrNo, "User_ImportPwd", gErrhandler.LastErrMsg
End Function

Private Function GetUserID(ByVal usrName As String, ByRef usrID As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   GetUserID = False
   Dim rowCount As Integer
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("SEARCH_USER_NAME", usrName, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("ORG_LstUser", ErrMsg, g_lTOTrans) Then Exit Function
   rowCount = val(g_SASC.GetValue("RECORD_COUNT"))
   If rowCount > 0 Then
      usrID = g_SASC.GetValue("USER_ID[0]")
   Else
      ErrMsg = ErrMsg & vbCrLf & ERR_FormatMsg(MSG_ORG_ERR_0062, "  UserName ") & usrName
      Exit Function
   End If
   
   GetUserID = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstUser")
   Err.Raise gErrhandler.LastErrNo, "ORG_LstUser", gErrhandler.LastErrMsg
End Function

Private Function ORG_DelUser(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   ORG_DelUser = False
   

   
   If m_lCurRow = 0 Then
      ErrMsg = MSG_ORG_ERR_0004
      Exit Function
   End If
   
   If ShowMsg(Format_MSG(MSG_ORG_ERR_0057, m_arr(m_lCurRow, CN_USER_NAME)), vbInformation + vbOKCancel) = vbCancel Then
      ORG_DelUser = True
      Exit Function
   End If
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("DEL_USER_ID", m_arr(m_lCurRow, CN_USER_ID), ErrMsg) Then Exit Function
  
   'Call service
   If Not SASC_CallService("ORG_DelUser", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refresh Grid
   If Not ORG_LstUser(m_sOrgID, ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   
   ORG_DelUser = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_DelUser")
   Err.Raise gErrhandler.LastErrNo, "ORG_DelUser", gErrhandler.LastErrMsg
End Function

Private Sub User_ResetPass()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim bRet As Boolean
   Dim frm As frmDOHSEC006_2
   Dim Password As String
   
   If m_lCurRow = 0 Then
      ShowMsg MSG_ORG_ERR_0004, vbInformation
      Exit Sub
   End If
   
   Set frm = New frmDOHSEC006_2
   frm.UserName = m_arr(m_lCurRow, CN_USER_NAME)
   frm.FirstName = m_arr(m_lCurRow, CN_FIRSTNAME)
   frm.LastName = m_arr(m_lCurRow, CN_LASTNAME)
   frm.Remark = m_arr(m_lCurRow, CN_REMARK)
   frm.Status = m_arr(m_lCurRow, CN_STATUS)
   frm.OrgID = m_sOrgID
   'frm.OrgDesc = usrOrg.ORG_NAME
   frm.Mode = ifResetPassword
   Load frm
   Do
      frm.Show vbModal
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
      
      Password = Trim$(frm.txtUser(1).Text)
      
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PASS_USER_ID", m_arr(m_lCurRow, CN_USER_ID), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PASS_USER_NAME", m_arr(m_lCurRow, CN_USER_NAME), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_PASSWORD", Password, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
  
   'Call service
      bRet = SASC_CallService("ORG_SetPwdUser", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "User_ResetPass")
   If frm Is Nothing Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "User_ResetPass", gErrhandler.LastErrMsg
End Sub

Private Function User_ResetPassImp(ByVal usrID As String, ByVal usrName As String, ByVal usrPwd As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   User_ResetPassImp = False
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("PASS_USER_ID", usrID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("PASS_USER_NAME", usrName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_PASSWORD", usrPwd, ErrMsg) Then Exit Function
  
   'Call service
   If Not SASC_CallService("ORG_SetPwdUser", ErrMsg, g_lTOTrans) Then
     ErrMsg = "ไม่สามารถ Reset Password ของ UserName " & usrName
     Exit Function
   End If
   
   If Not SASC_RetOK(ErrMsg) Then
     Exit Function
   End If
   User_ResetPassImp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "User_ResetPassImp")
   Err.Raise gErrhandler.LastErrNo, "User_ResetPassImp", gErrhandler.LastErrMsg
End Function

Private Sub ORG_UpdUser()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim bRet As Boolean
   Dim frm As frmDOHSEC006_2
   Dim UserName As String
   Dim FirstName  As String
   Dim LastName As String
   Dim Remark As String
   Dim Status As String
   Dim Password As String
   Dim OrgID As String
   'Get user keyin
   
   If Len(m_sOrgID) = 0 Then
      ShowMsg MSG_ORG_ERR_0003, vbInformation, g_SASC.fmtDBErrMsg
      mLock.UnlockUI
      usrOrg.SetFocus
      Exit Sub
   End If
   
   If m_lCurRow = 0 Then
      ErrMsg = MSG_ORG_ERR_0008
      GoTo DISPLAY_ERR
   End If
   
   Set frm = New frmDOHSEC006_2
   frm.UserName = m_arr(m_lCurRow, CN_USER_NAME)
   frm.FirstName = m_arr(m_lCurRow, CN_FIRSTNAME)
   frm.LastName = m_arr(m_lCurRow, CN_LASTNAME)
   frm.Remark = m_arr(m_lCurRow, CN_REMARK)
   frm.Status = m_arr(m_lCurRow, CN_STATUS)
   frm.OrgID = m_sOrgID
   'frm.OrgDesc = usrOrg.ORG_NAME
   frm.Mode = ifEdit
   Load frm
   Do
      frm.Show vbModal
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
            
      OrgID = frm.OrgID
      UserName = Trim$(frm.txtUser(0).Text)
      FirstName = Trim$(frm.txtUser(2).Text)
      LastName = Trim$(frm.txtUser(3).Text)
      Remark = Trim$(frm.txtUser(4).Text)
      Status = IIf(frm.cboStatus.ListIndex = 0, CODE_STATUS_E, CODE_STATUS_D)
      Password = Trim$(frm.txtUser(1).Text)
      
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("UPD_USER_ID", m_arr(m_lCurRow, CN_USER_ID), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_ID", OrgID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("UPD_USER_NAME", UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FIRSTNAME", FirstName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("LASTNAME", LastName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("STATUS", Status, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_PASSWORD", Password, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      'Call service
      bRet = SASC_CallService("ORG_UpdUser", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   
   'Refresh Grid
   If Not ORG_LstUser(m_sOrgID, ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_User")
   If frm Is Nothing Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "ORG_UpdUser", gErrhandler.LastErrMsg
End Sub


Private Sub init_grid()
On Error GoTo ErrHandle
Dim col As JSColumn

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("ID", jgexText, jgexEditNone)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("ชื่อผู้ใช้", jgexText, jgexEditNone)
   col.Width = 800
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("ชื่อ", jgexText, jgexEditNone)
   col.Width = 800
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("สกุล", jgexText, jgexEditNone)
   col.Width = 800
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("สถานะ", jgexText, jgexEditNone)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.HasValueList = True
   col.ValueList.Clear
   col.ValueList.Add CODE_STATUS_E, DESC_STATUS_E
   col.ValueList.Add CODE_STATUS_D, DESC_STATUS_D
      
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grdex = New CGridEX
   Call m_grdex.InitObject(GridEX1, m_arr, , True)
   Call Theme_SetGrid(m_grdex)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_grid")
   Err.Raise gErrhandler.LastErrNo, "init_grid", gErrhandler.LastErrMsg
End Sub



Private Function ORG_LstUser(ByVal OrgID As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long, Row As Long
   Dim arr(0 To CN_COL_COUNT - 1) As String
      
   ORG_LstUser = False
   
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_ID", OrgID, ErrMsg) Then Exit Function
      
   'Call service
   If Not SASC_CallService("ORG_LstUser", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_arr.Clear
   For i = 0 To n - 1
      arr(CN_USER_ID) = g_SASC.GetValue("USER_ID", i)
      arr(CN_USER_NAME) = g_SASC.GetValue("USER_NAME", i)
      arr(CN_FIRSTNAME) = g_SASC.GetValue("FIRSTNAME", i)
      arr(CN_LASTNAME) = g_SASC.GetValue("LASTNAME", i)
      arr(CN_STATUS) = g_SASC.GetValue("STATUS", i)
      arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
      arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      Call m_arr.Add(arr)
      
      If m_USER_ID = arr(CN_USER_ID) Then Row = i + 1
   Next i
   If Row = 0 Then
      If m_lCurRow > m_arr.ItemCount Then
         Row = m_arr.ItemCount
      ElseIf m_lCurRow = 0 Then
         Row = 1
      End If
   End If
   m_lCurRow = Row
   
   m_grdex.Rebind
   GridEX1.MoveToRowIndex Row
   
   ORG_LstUser = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstUser")
   Err.Raise gErrhandler.LastErrNo, "ORG_LstUser", gErrhandler.LastErrMsg
End Function



Private Sub cmdTaskbar_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Select Case Index
      Case 0 'Add
         Call ORG_InsUser
         
      Case 1 'Edit
         Call ORG_UpdUser
            
      Case 2 'Delete
         If Not ORG_DelUser(s) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If

      Case 3 'Reset password
         Call User_ResetPass

      Case 4 'import
         If Not User_Import(s) Then
            If Len(s) > 0 Then ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         Else
            ShowMsg ERR_FormatMsg(MSG_ORG_ERR_0054, "Import file"), vbInformation
         End If

      Case 5 'exit
         mLock.UnlockUI
         Unload Me
         Exit Sub
         
      Case 6 'สอบถาม
         frmUserList.Mode = 2
         frmUserList.Show vbModal, Me
         Unload frmUserList
         
      Case 7 'Reset Password From Import
          If Not User_ImportPwd(s) Then
            If Len(s) > 0 Then ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         Else
            ShowMsg ERR_FormatMsg(MSG_ORG_ERR_0054, "Reset Password "), vbInformation
         End If
      
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTaskbar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   Static f As Long
   
   If f = 0 Then
      f = 1
      usrOrg.SetFocus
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
   Dim s As String
   
   Set mLock = New clsLockUI
   Call Theme_SetForm(Me)
   Call init_grid
   m_grdex.Rebind
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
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
   Set mLock = Nothing
   Set m_arr = Nothing
   Set m_grdex = Nothing
   RestoreStatus
   Set frmDOHSEC006 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Refresh_Detail
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub usrOrg_CodeChange()
On Error GoTo ErrHandle
   Dim s As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If usrOrg.isValidCode Then
      m_sOrgID = usrOrg.ORG_ID
      m_sOrgCode = usrOrg.ORG_CODE
      
      If Not ORG_LstUser(m_sOrgID, s) Then
         Call ShowMsg(s, vbInformation, g_SASC.fmtDBErrMsg)
      End If
   Else
      m_arr.Clear
      m_grdex.Rebind
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "usrOrg_CodeChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


