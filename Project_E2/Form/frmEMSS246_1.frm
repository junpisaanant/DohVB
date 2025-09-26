VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS246_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7185
   ClientLeft      =   2055
   ClientTop       =   2925
   ClientWidth     =   10590
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7185
   ScaleWidth      =   10590
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2460
      Left            =   60
      TabIndex        =   23
      Top             =   60
      Width           =   10470
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   9015
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1620
         Width           =   1230
      End
      Begin VB.ComboBox cboEQ_Status 
         Height          =   315
         ItemData        =   "frmEMSS246_1.frx":0000
         Left            =   6855
         List            =   "frmEMSS246_1.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   1950
         Width           =   3375
      End
      Begin VB.CheckBox chkOtherDoh 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกเครื่องจักรกลจากศูนย์ฯอื่น"
         Height          =   285
         Left            =   5520
         TabIndex        =   3
         Top             =   540
         Width           =   2955
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2280
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   540
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2280
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   900
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Cap 
         Caption         =   "..."
         Height          =   300
         Left            =   2280
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1980
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Make 
         Caption         =   "..."
         Height          =   300
         Left            =   2280
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1620
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Eng 
         Caption         =   "..."
         Height          =   300
         Left            =   2280
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1260
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8910
         TabIndex        =   18
         Top             =   540
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8910
         TabIndex        =   19
         Top             =   900
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDoh_id 
         Height          =   315
         Left            =   1590
         TabIndex        =   7
         Top             =   1260
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtMake_id 
         Height          =   315
         Left            =   1590
         TabIndex        =   9
         Top             =   1620
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtEff_id 
         Height          =   315
         Left            =   1590
         TabIndex        =   11
         Top             =   1980
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   1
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
      Begin EMS.SmartTextBox txtRunning 
         Height          =   315
         Left            =   6855
         TabIndex        =   13
         Top             =   900
         Width           =   990
         _ExtentX        =   1746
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   6855
         TabIndex        =   14
         Top             =   1260
         Width           =   990
         _ExtentX        =   1746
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
      Begin EMS.SmartTextBox txtRegNo 
         Height          =   315
         Left            =   6855
         TabIndex        =   15
         Top             =   1620
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin EMS.SmartTextBox txtDoh_name 
         Height          =   315
         Left            =   2610
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   1260
         Width           =   2535
         _ExtentX        =   4471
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
      Begin EMS.SmartTextBox txtMake_name 
         Height          =   315
         Left            =   2610
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1620
         Width           =   2535
         _ExtentX        =   4471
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
      Begin EMS.SmartTextBox txtEff_name 
         Height          =   315
         Left            =   2610
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1980
         Width           =   2535
         _ExtentX        =   4471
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   0
         Left            =   2610
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   540
         Width           =   2535
         _ExtentX        =   4471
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   2610
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   900
         Width           =   2535
         _ExtentX        =   4471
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   0
         Left            =   1590
         TabIndex        =   0
         Top             =   540
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   1
         Left            =   1590
         TabIndex        =   4
         Top             =   900
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8400
         TabIndex        =   37
         Top             =   1650
         Width           =   555
      End
      Begin VB.Label lblEQ_Status 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5220
         TabIndex        =   36
         Top             =   1980
         Width           =   1545
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   35
         Top             =   540
         Width           =   1260
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   1320
         TabIndex        =   34
         Top             =   900
         Width           =   180
      End
      Begin VB.Label lblCond 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เครื่องจักรงานเงินทุน ฯ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1620
         TabIndex        =   33
         Top             =   180
         Width           =   6210
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปี ค.ศ."
         Height          =   195
         Index           =   3
         Left            =   6300
         TabIndex        =   29
         Top             =   1290
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Running Number"
         Height          =   195
         Index           =   1
         Left            =   5565
         TabIndex        =   28
         Top             =   930
         Width           =   1200
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขทะเบียน"
         Height          =   195
         Index           =   5
         Left            =   5520
         TabIndex        =   27
         Top             =   1650
         Width           =   1245
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   315
         TabIndex        =   26
         Top             =   1245
         Width           =   1200
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         Height          =   195
         Index           =   2
         Left            =   930
         TabIndex        =   25
         Top             =   1620
         Width           =   585
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสสมรรถนะ"
         Height          =   195
         Index           =   4
         Left            =   555
         TabIndex        =   24
         Top             =   1980
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   21
      Top             =   6750
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9255
      TabIndex        =   22
      Top             =   6750
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4110
      Left            =   60
      TabIndex        =   20
      Top             =   2580
      Width           =   10440
      _ExtentX        =   18415
      _ExtentY        =   7250
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS246_1.frx":0004
      FormatStyle(2)  =   "frmEMSS246_1.frx":0160
      FormatStyle(3)  =   "frmEMSS246_1.frx":0210
      FormatStyle(4)  =   "frmEMSS246_1.frx":02C4
      FormatStyle(5)  =   "frmEMSS246_1.frx":039C
      FormatStyle(6)  =   "frmEMSS246_1.frx":0454
      FormatStyle(7)  =   "frmEMSS246_1.frx":0534
      ImageCount      =   0
      PrinterProperties=   "frmEMSS246_1.frx":0554
   End
End
Attribute VB_Name = "frmEMSS246_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS246_1"
Private Const SCREEN_ID = "EMSS246_1"
Private Const TITLE_NAME = "ข้อมูลหมายเลขรหัสกรม"
Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long

Private Const CONST_DOH_ID = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQ_DOH_NO = 2
Private Const CONST_EQ_TYPE_NAME = 3
Private Const CONST_EQ_CAP_NAME = 4
Private Const CONST_EQ_MAKE_NAME = 5
Private Const CONST_LICENSE_NUM = 6
Private Const CONST_CHASSIS_NUM = 7
Private Const CONST_ENGINE_CUR_NUM = 8
Private Const CONST_ORG_NAME = 9
Private Const CONST_ORG_RENT_NAME = 10
Private Const CONST_ORG_CODE = 11
Private Const CONST_EQ_STATUS = 12
Private Const CONST_DISPOSAL_DATE = 13
Private Const CONST_RENT_GROUP_NAME = 14
Private Const CONST_COL_COUNT = 15
Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private m_colClsSup As Collection
Private iModeOld As Enum_ScrMode
Private BUDGET_EQUIP_TYPE As String

Private msDoh_id As String
Private m_Doh_no As String
Private m_Cancel As Boolean
Private m_EQ_DOH_NO As String
Private m_EQ_TYPE_NAME As String
Private Const mConstMachineFormat13 = "__-_____-____-__"
Private Const mConstMachineFormat14 = "__-_____-____-__-_"
Private Const mConstMachineMask13 = "##-#####-####-##"
Private Const mConstMachineMask14 = "##-#####-####-##-#"

Private mCArray_EquipStatus As CgrdArray
Private Enum COL
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
   count
End Enum

Private SERVICE_OPTION  As String
Private OTHER_DOH_OPTION As String

Public Property Let mSERVICE_OPTION(pData As String)
   SERVICE_OPTION = pData
End Property

Public Property Let mOTHER_DOH_OPTION(pData As String)
   OTHER_DOH_OPTION = pData
End Property

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
   SelectCancel = m_Cancel
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property
Public Property Get DOH_NO() As String
On Error GoTo ErrHandle

      DOH_NO = m_Doh_no
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_NO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_NO", gErrhandler.LastErrMsg
End Property
Public Property Get DOH_ID() As String
On Error GoTo ErrHandle

      DOH_ID = msDoh_id
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_ID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_ID", gErrhandler.LastErrMsg
End Property
Public Property Get EQ_DOH_NO() As String
On Error GoTo ErrHandle

      EQ_DOH_NO = m_EQ_DOH_NO
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_NO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_NO", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_TYPE_NAME() As String
On Error GoTo ErrHandle

      EQ_TYPE_NAME = m_EQ_TYPE_NAME
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_NO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_NO", gErrhandler.LastErrMsg
End Property

Private Sub chkOtherDoh_Click()
   If chkOtherDoh.value = 0 Then
      cmdOrg(0).Enabled = False
      cmdOrg(1).Enabled = False
      mskOrgCode(0).Enabled = False
      mskOrgCode(1).Enabled = False
      mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
      mskOrgCode(0).tag = gUser.ORG_ID
      txtOrgName(0).Text = gUser.ORG_NAME
'      mskOrgCode(0).Text = "___-__"
'      mskOrgCode(0).tag = ""
'      txtOrgName(0).Text = ""
      mskOrgCode(1).Text = "___-__"
      mskOrgCode(1).tag = ""
      txtOrgName(1).Text = ""
   Else
      cmdOrg(0).Enabled = True
      cmdOrg(1).Enabled = True
      mskOrgCode(0).Enabled = True
      mskOrgCode(1).Enabled = True
'      mskOrgCode(0).Text = Format_OrgAddress(gUser.Org_FullCode)
'      mskOrgCode(0).tag = gUser.Org_ID
'      txtOrgName(0).Text = gUser.Org_Name
      mskOrgCode(0).Text = "___-__"
      mskOrgCode(0).tag = ""
      txtOrgName(0).Text = ""
      mskOrgCode(1).Text = "___-__"
      mskOrgCode(1).tag = ""
      txtOrgName(1).Text = ""
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   cmdChoose.Enabled = False
   mLock.UnlockUI
   If mskOrgCode(0).Enabled Then
      mskOrgCode(0).SetFocus
   Else
      If txtDoh_id.Enabled Then txtDoh_id.SetFocus
   End If
   
   cmdOrg(0).Enabled = False
   cmdOrg(1).Enabled = False
   mskOrgCode(0).Enabled = False
   mskOrgCode(1).Enabled = False
   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   mskOrgCode(0).tag = gUser.ORG_ID
   txtOrgName(0).Text = gUser.ORG_NAME

   mskOrgCode(1).Text = "___-__"
   mskOrgCode(1).tag = ""
   txtOrgName(1).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle
   txtOrgName(Index).Text = ""
   mskOrgCode(Index).tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgcode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCode_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String
Dim sSERVICE_OPTION As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mskOrgCode(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = vbKeyReturn Then
      If Not Validate_Org(mskOrgCode(Index), , lblORG(Index).Caption) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
         sSERVICE_OPTION = "I"
      If Not LoadDataOrg(mskOrgCode(Index), lblORG(Index).Caption, sOrg_name, sOrg_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrgName(Index).Text = sOrg_name
      mskOrgCode(Index).tag = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS229
Dim sData As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229

'   If chkOrg_int = Check_True Then frm.gService_Type = "D" Else
   frm.gService_Type = "E"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   Load frm
   frm.show vbModal

   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgCode(Index).Text = Format_Org(sData)
      txtOrgName(Index).Text = frm.gORG_NAME
      mskOrgCode(Index).tag = frm.gORG_ID
   End If
   mLock.UnlockUI
   If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus
   Unload frm

'   Frm.gService_Type = "D"
'   Frm.gAmphur_Level = "N"
'   Frm.gStatus = "Y"
'
'   Load Frm
'   Frm.Show vbModal
'
'   If Not Frm.SelectCancel Then
'      sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
'      mskOrgCode(Index).Text = Format_Org(sData)
'      txtOrgName(Index).Text = Frm.gORG_NAME
'      mskOrgCode(Index).Tag = Frm.gORG_ID
'   End If
'
'   mLock.UnlockUI
'   If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus
'   Unload Frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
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
   
   If Not ValidateData Then
      Call ClearGrid
      GoTo BEFORE_EXIT
   End If
   If Not MySearchClick Then
      cmdChoose.Enabled = False
      Call ClearGrid
      txtDoh_id.SetFocus
   Else
      cmdChoose.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
   End If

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
Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Colcount As Long
Dim RowCount As Long
Dim sData As String
Dim sDOH_ID As String
Dim sMake_id As String
Dim sEff_id As String
Dim sRun As String
Dim sYear As String
Dim sReg As String, sReg_like As String
Dim pData() As String
Dim i As Long
Dim lRows As Long
Dim lCols As Long
Dim blnFlagOverLimitRows As Boolean
Dim blnEOF As Boolean
Dim sEQ_STATUS As String
Dim sStatus As String

   MySearchClick = False

   sDOH_ID = Trim$(txtDoh_id.Text)
   sMake_id = Trim$(txtMake_id.Text)
   sEff_id = Trim$(txtEff_id.Text)
   sRun = Trim$(txtRunning.Text)
   sYear = Trim$(txtYear.Text)
   sReg = ReplaceStarWithPercent(Trim$(txtRegNo.Text), sReg_like)
   sEQ_STATUS = mCArray_EquipStatus(cboEQ_Status.listIndex + 1, COL.EQUIP_STATUS)
   
   If cboStatus.Text <> "" Then
      Select Case cboStatus.Text
         Case "ทั้งหมด"
            sStatus = ""
         Case "ที่มีอยู่"
            sStatus = "Y"
         Case "จำหน่ายแล้ว"
            sStatus = "D"
      End Select
   Else
      sStatus = ""
   End If
   
   Call ClearGrid
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "EQ_STATUS", sEQ_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sMake_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_CAP_CODE", sEff_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_NUM", sRun) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LICENSE_NUM", sReg) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LICENSE_NUM_LIKE", sReg_like) Then GoTo BEFORE_EXIT
   

   
   If mskOrgCode(0).tag <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FR", Replace(mskOrgCode(0).Text, "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode(1).tag <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", Replace(mskOrgCode(1).Text, "-", "")) Then GoTo BEFORE_EXIT
   Else
      If mskOrgCode(0).tag <> "" Then
         If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", Replace(mskOrgCode(0).Text, "-", "")) Then GoTo BEFORE_EXIT
      End If
   End If
'   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Trim$(sStatus) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DISPOSAL_STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E1_LstEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

      blnFlagOverLimitRows = True
   
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To RowCount - 1
      lCols = 1
      sData = gSASc.SASDGetValue(rcode, "RECORD" & "[" & lRows & "]")
      pData(CONST_DOH_ID) = GetParam(sData, lCols, blnEOF)
      pData(CONST_DOH_NO) = Format_Machine(GetParam(sData, lCols, blnEOF))
      pData(CONST_EQ_DOH_NO) = Format_DohId(GetParam(sData, lCols, blnEOF))
      pData(CONST_EQ_TYPE_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_EQ_CAP_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_LICENSE_NUM) = GetParam(sData, lCols, blnEOF)
      pData(CONST_CHASSIS_NUM) = GetParam(sData, lCols, blnEOF)
      pData(CONST_ENGINE_CUR_NUM) = GetParam(sData, lCols, blnEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_EQ_MAKE_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lCols, blnEOF)
      pData(CONST_EQ_STATUS) = GetParam(sData, lCols, blnEOF)
      pData(CONST_DISPOSAL_DATE) = GetParam(sData, lCols, blnEOF)
      pData(CONST_RENT_GROUP_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, blnEOF)
      
      pData(CONST_ORG_RENT_NAME) = GetParam(sData, lCols, blnEOF)
      
      
    
    
      mCArray.Add pData
   Next lRows

   mCGridEX.Rebind
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & RowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   
   MySearchClick = True

   If Not gSASc.SASDFree(pSASD) Then
      MsgBox "SASD Free Error : " & gSASc.GetLastError
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function
Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mLock.UnlockUI
   If mskOrgCode(0).Enabled Then
      mskOrgCode(0).SetFocus
   Else
      If txtDoh_id.Enabled Then txtDoh_id.SetFocus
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Set mCArray_EquipStatus = New CgrdArray
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetTabIndex
   Call ClearGrid

   If OTHER_DOH_OPTION = "N" Then
      chkOtherDoh.Visible = False
   End If

   BUDGET_EQUIP_TYPE = gCurrBudgetType
   Select Case gCurrBudgetType
   Case gBudgetEquipType.Gov_Code
      lblCond.Caption = "เครื่องจักรกล" & gBudgetEquipType.Gov_Desc
   Case gBudgetEquipType.NonGov_Code
      lblCond.Caption = "เครื่องจักรกล" & gBudgetEquipType.NonGov_Desc
   Case Else
      lblCond.Caption = "ไม่สามารถระบุประเภทเงินของเครื่องจักรกลได้"
   End Select
   Call LoadDataEquipStatus
   
   'cboStatus.AddItem ""
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ที่มีอยู่"
   cboStatus.AddItem "จำหน่ายแล้ว"
   cboStatus.listIndex = 1
   
   'chkOtherDoh.Visible = OTHER_DOH

   m_Cancel = True
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   
   cmdOrg(0).Enabled = False
   cmdOrg(1).Enabled = False
   mskOrgCode(0).Enabled = False
   mskOrgCode(1).Enabled = False
   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   mskOrgCode(0).tag = gUser.ORG_ID
   txtOrgName(0).Text = gUser.ORG_NAME

   mskOrgCode(1).Text = "___-__"
   mskOrgCode(1).tag = ""
   txtOrgName(1).Text = ""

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

   Screen.MousePointer = m_lMousePointer
   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set mLock = Nothing
   'Set frmEMSS246_1 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle

   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is ComboBox Then
         If obj.Name <> "cboStatus" Then
            obj.listIndex = -1
         Else
            obj.listIndex = 1 'ที่มีอยู่
         End If
      End If
   Next obj
   Call GridRebind(0)
   chkOtherDoh.value = 0
   mskOrgCode(0).Text = "___-__"
   mskOrgCode(1).Text = "___-__"
   If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรหัสกรม", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สมรรถนะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ปัจจุบัน", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯต้นสังกัด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯผู้ให้เช่าปัจจุบัน", 6, jgexAlignLeft)

   m_TotalWidth = 43

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind

   mCGridEX.ColumnFormat(CONST_DOH_ID + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_DOH_NO + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_EQ_DOH_NO + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_EQ_TYPE_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_EQ_CAP_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_EQ_MAKE_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_LICENSE_NUM + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_CHASSIS_NUM + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_ENGINE_CUR_NUM + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_ORG_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_ORG_RENT_NAME + 1) = cfNone



   grdData.Columns(CONST_DOH_ID + 1).Width = 0
   grdData.Columns(CONST_DOH_NO + 1).Width = 1860
   grdData.Columns(CONST_EQ_DOH_NO + 1).Width = 1965
   grdData.Columns(CONST_EQ_TYPE_NAME + 1).Width = 2550
   grdData.Columns(CONST_EQ_CAP_NAME + 1).Width = 2850
   grdData.Columns(CONST_EQ_MAKE_NAME + 1).Width = 1080
   grdData.Columns(CONST_LICENSE_NUM + 1).Width = 1695
   grdData.Columns(CONST_CHASSIS_NUM + 1).Width = 1935
   grdData.Columns(CONST_ENGINE_CUR_NUM + 1).Width = 2280
   grdData.Columns(CONST_ORG_NAME + 1).Width = 2820
   grdData.Columns(CONST_ORG_RENT_NAME + 1).Width = 2820

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Myselect Then
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Cap_Click()
On Error GoTo ErrHandle
Dim sData As String
Dim frm As frmEMSS131
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateData_id Then
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   Else
      Screen.MousePointer = vbHourglass
      Set frm = New frmEMSS131
      frm.EQ_TYPE_CODE = Trim$(txtDoh_id.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.show vbModal
         If Not frm.SelectCancel Then
            If Trim$(txtDoh_id.Text) = "" Then
               txtDoh_id.Text = frm.EQ_TYPE_CODE
            End If
            txtEff_id.Text = frm.EQ_CAP_CODE
            txtEff_name.Text = frm.EQ_CAP_NAME
         End If
      End If
      Unload frm
      Screen.MousePointer = vbDefault
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Eng_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtDoh_id.Text = frm.gId
         txtDoh_name.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Make_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS130
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      txtMake_id.Text = frm.gBrandId
      txtMake_name.Text = frm.gBrandName
   End If
   Unload frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Make_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Myselect Then
      Unload Me
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

 Property Get sDOH_ID() As String
 
   sDOH_ID = msDoh_id ' รหัสกรม
   
 End Property

Private Function ValidateData_id() As Boolean
On Error GoTo ErrHandle

   ValidateData_id = False
   
   If Trim$(txtDoh_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblData(0).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtDoh_id.Text) Or Len(Trim$(txtDoh_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblData(0).Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
  
   ValidateData_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function Myselect() As Boolean
On Error GoTo ErrHandle

   Myselect = False
   
   If mCArray.ItemCount > 0 Then
      msDoh_id = mCArray.data(grdData.RowIndex(grdData.row), 0)
      m_Doh_no = mCArray.data(grdData.RowIndex(grdData.row), 1)
      m_EQ_DOH_NO = mCArray.data(grdData.RowIndex(grdData.row), 2)
      m_EQ_TYPE_NAME = mCArray.data(grdData.RowIndex(grdData.row), 3)
      m_Cancel = False
      Myselect = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Myselect")
   Err.Raise gErrhandler.LastErrNo, "Myselect", gErrhandler.LastErrMsg
End Function

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If Myselect Then
         Unload Me
      Else
         Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sYear As String
Dim sRunning As String
Dim sOrg_ID As String
Dim sOrg_name As String
   ValidateData = False

   sYear = Trim$(txtYear.Text)
   sRunning = Trim$(txtRunning.Text)
   
         If mskOrgCode(0).Text <> "___-__" Then
            If Len(txtOrgName(0).Text) = 0 Then
               If Not LoadDataOrg(mskOrgCode(0), lblORG(0).Caption, sOrg_name, sOrg_ID, "I") Then mLock.UnlockUI: If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus: GoTo BEFORE_EXIT
                  txtOrgName(0).Text = sOrg_name
                  mskOrgCode(0).tag = sOrg_ID
            End If
         End If
         
         If mskOrgCode(1).Text <> "___-__" Then
            If Len(txtOrgName(1).Text) = 0 Then
               If Not LoadDataOrg(mskOrgCode(1), lblORG(1).Caption, sOrg_name, sOrg_ID, "I") Then mLock.UnlockUI: If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus: GoTo BEFORE_EXIT
                  txtOrgName(1).Text = sOrg_name
                  mskOrgCode(1).tag = sOrg_ID
            End If
         End If
         
         If Not Validate_MskOrgAddress(mskOrgCode(0), False, lblORG(0).Caption) Then
            mskOrgCode(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not Validate_MskOrgAddress(mskOrgCode(1), False, lblORG(1).Caption) Then
            mskOrgCode(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckOrgFromTo(mskOrgCode(0).Text, mskOrgCode(1).Text, _
                               lblORG(0).Caption, lblORG(1).Caption) Then
               mskOrgCode(0).SetFocus
               GoTo BEFORE_EXIT
         End If
         
   If Len(Trim$(txtDoh_id.Text)) = 0 And Len(Trim$(txtMake_id.Text)) = 0 _
      And Len(Trim$(txtEff_id.Text)) = 0 And Len(sRunning) = 0 _
      And Len(sYear) = 0 And Len(Trim$(txtRegNo.Text)) = 0 _
      And cboEQ_Status.listIndex < 1 Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '*********รหัสเครื่องจักร********'
   If Len(Trim$(txtDoh_id.Text)) > 0 Then
      If Not ValidateEng_id(txtDoh_id, txtDoh_name, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
   End If
   
   '************* ยี่ห้อ ************
   If Trim$(txtMake_id.Text) <> "" Then
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If
   
   '************* รหัสสมรรถนะ ************
   If Trim$(txtEff_id.Text) <> "" Then
      If Not ValidateCap_id Then GoTo BEFORE_EXIT
   End If
   
   '************* Running ************
   If sRunning <> "" Then
      If Not IsNumeric(sRunning) Or Len(sRunning) <= 0 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, "Running Number", "ต้องเป็นตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRunning.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '************* EQ_YY ************
   If sYear <> "" Then
      If Not IsNumeric(sYear) Or Len(sYear) <> 4 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, "ปีค.ศ.", "ต้องเป็นตัวเลข 4 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear.SetFocus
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

Private Function GetDataOrg(Index As Long, Optional ByVal pReport202 As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim sOrg_name As String
   Dim sOrg_ID As String
   Dim sSERVICE_OPTION As String
      GetDataOrg = False
   If Not Validate_Org(mskOrgCode(Index), , lblORG(Index).Caption) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      sSERVICE_OPTION = "E"
      If Not LoadDataOrg(mskOrgCode(Index), lblORG(Index).Caption, sOrg_name, sOrg_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrgName(Index).Text = sOrg_name
      mskOrgCode(Index).tag = sOrg_ID
      GetDataOrg = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataOrg")
   Err.Raise gErrhandler.LastErrNo, "GetDataOrg", gErrhandler.LastErrMsg
End Function


Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateMake_id() As Boolean
On Error GoTo ErrHandle
ValidateMake_id = False

   If txtMake_id.Locked = True Then ValidateMake_id = True: GoTo BEFORE_EXIT

   If Trim$(txtMake_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสยี่ห้อ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtMake_id.Text) Or Len(Trim$(txtMake_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสยี่ห้อ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataMake_id Then
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateMake_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMake_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMake_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateCap_id() As Boolean
On Error GoTo ErrHandle
ValidateCap_id = False

   If txtMake_id.Locked = True Then ValidateCap_id = True: GoTo BEFORE_EXIT

   If Trim$(txtEff_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEff_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtEff_id.Text) Or Len(Trim$(txtEff_id.Text)) <> 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEff_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataCap Then
      mLock.UnlockUI
      txtEff_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateCap_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCap_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateCap_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMake_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   LoadDataMake_id = False
   
   sBrandId = Trim$(txtMake_id.Text)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสยี่ห้อ") Then GoTo BEFORE_EXIT

   'Output Data
   txtMake_name.Text = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")


   LoadDataMake_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสเครื่องจักร") Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataCap(Optional bNonShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sCode As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

   LoadDataCap = False

   sID = Trim$(txtDoh_id.Text)
   sCode = Trim$(txtEff_id.Text)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipCap", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, "E1_GetEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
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
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

'  Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")

   If bNonShowMsg And Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสสมรรถนะ") Then
      txtEff_name.Text = ""
      GoTo BEFORE_EXIT
   End If
   'Output Data
   txtEff_name.Text = gSASc.SASDGetValue(rcode, "EQ_CAP_NAME")
   
   LoadDataCap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCap")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCap", gErrhandler.LastErrMsg
End Function

Public Function Format_DohId(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True) As String
On Error GoTo ErrHandle
If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
   If pData <> "" Then
      If isIncludeSpace Then
         '"##-#####-####-##-#"
         Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2) & "-" & Mid(pData, 14, 1)
      Else
         Format_DohId = Replace(pData, "-", "")
      End If
   Else
      Format_DohId = gConstMachineFormat9
   End If
Else 'นอกเงินทุน
   If pData <> "" Then
      If isIncludeSpace Then
         '"##-#####-####-##"
         Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2)
      Else
         Format_DohId = Replace(pData, "-", "")
      End If
   Else
      Format_DohId = gConstMachineFormat8
   End If
End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_DohId")
   Err.Raise gErrhandler.LastErrNo, "Format_DohId", gErrhandler.LastErrMsg
End Function

Private Sub txtDoh_id_Change()
On Error GoTo ErrHandle

   txtDoh_name.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoh_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtDoh_id.Text)) > 0 Then
         If Not ValidateEng_id(txtDoh_id, txtDoh_name, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoh_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEff_id_Change()
On Error GoTo ErrHandle

   txtEff_name.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEff_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEff_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not ValidateData_id Then
         GoTo BEFORE_EXIT:
      End If
      If Trim$(txtEff_id.Text) <> "" Then
         If Not ValidateCap_id Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEff_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_Change()
On Error GoTo ErrHandle

   txtMake_name.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Trim$(txtMake_id.Text) <> "" Then
         If Not ValidateMake_id Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRegNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub




Private Function LoadDataEquipStatus() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(COL.count) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadDataEquipStatus = False

   Call mCArray_EquipStatus.init(COL.count)
   mCArray_EquipStatus.Clear
   
   cboEQ_Status.Clear

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, "E1_LstEquipStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   out_EQ_STATUS = SASDGetValue(gSASc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSASc, rcode, "EQ_STATUS_NAME")
   RowCount = val(SASDGetValue(gSASc, rcode, row_count))
   
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   cboEQ_Status.AddItem ""
   mCArray_EquipStatus.Add pData
   For i = 0 To RowCount - 1
      pData(COL.EQUIP_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQUIP_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray_EquipStatus.Add pData
      Call cboEQ_Status.AddItem(pData(COL.EQUIP_STATUS_NAME))
   Next i

   LoadDataEquipStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRegion")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

   cmdChoose.Enabled = mCArray.ItemCount > 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   mskOrgCode(0).TabIndex = Index
   Index = Index + 1
   cmdOrg(0).TabIndex = Index
   Index = Index + 1
   mskOrgCode(1).TabIndex = Index
   Index = Index + 1
   cmdOrg(1).TabIndex = Index
   Index = Index + 1
   txtDoh_id.TabIndex = Index
   Index = Index + 1
   cmdId_Eng.TabIndex = Index
   Index = Index + 1
   txtMake_id.TabIndex = Index
   Index = Index + 1
   cmdId_Make.TabIndex = Index
   Index = Index + 1
   txtEff_id.TabIndex = Index
   Index = Index + 1
   cmdId_Cap.TabIndex = Index
   
   Index = Index + 1
   chkOtherDoh.TabIndex = Index
   Index = Index + 1
   txtRunning.TabIndex = Index
   Index = Index + 1
   txtYear.TabIndex = Index
   Index = Index + 1
   txtRegNo.TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cboEQ_Status.TabIndex = Index

   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   cmdChoose.TabIndex = Index
   Index = Index + 1
   cmdClose.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

